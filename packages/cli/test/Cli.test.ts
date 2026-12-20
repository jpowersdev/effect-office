import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import { Detect, Docx, Opc, Pdf, Pptx, Xlsx } from "@jpowersdev/effect-office"
import { applyPatch, decodePatchJson, diffBytes, inspectBytes } from "@jpowersdev/effect-office-cli"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as ChildProcess from "node:child_process"
import * as Fs from "node:fs"
import * as Os from "node:os"
import * as Path from "node:path"

const distBinPath = Path.resolve(import.meta.dirname, "../dist/bin.js")
const binPath = Fs.existsSync(distBinPath)
  ? distBinPath
  : Path.resolve(import.meta.dirname, "../src/bin.ts")
const examplesDir = Path.resolve(import.meta.dirname, "../../../examples")

const runBin = (
  args: ReadonlyArray<string>,
  options?: { readonly cwd?: string; readonly input?: string; readonly env?: NodeJS.ProcessEnv }
): { readonly status: number; readonly stdout: string; readonly stderr: string } => {
  const res = ChildProcess.spawnSync(process.execPath, [binPath, ...args], {
    cwd: options?.cwd,
    input: options?.input,
    env: { ...process.env, ...options?.env },
    encoding: "utf8"
  })
  return {
    status: res.status ?? 1,
    stdout: res.stdout ?? "",
    stderr: res.stderr ?? ""
  }
}

const makeTempDir = (): string => Fs.mkdtempSync(Path.join(Os.tmpdir(), "effect-office-cli-"))

// Minimal valid 4x2 PNG header
const samplePng = new Uint8Array([
  0x89,
  0x50,
  0x4e,
  0x47,
  0x0d,
  0x0a,
  0x1a,
  0x0a,
  0x00,
  0x00,
  0x00,
  0x0d,
  0x49,
  0x48,
  0x44,
  0x52,
  0x00,
  0x00,
  0x00,
  0x04,
  0x00,
  0x00,
  0x00,
  0x02
])

it.layer(NodeServices.layer)("effect-office-cli", (it) => {
  it.effect("inspectBytes and diffBytes work across Word, Excel, and PowerPoint", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(
        Pptx.setMetadata({ title: "Board Deck" }),
        Pptx.append([
          Pptx.slide("Two Content", {
            title: "Agenda",
            placeholders: { 1: ["Topic A"], 2: ["Topic B"] },
            notes: "Keep crisp"
          })
        ])
      )
      const deckBytes = yield* Pptx.encode(deck)
      const summary = yield* inspectBytes(deckBytes, { filename: "board.pptx" })
      assert.strictEqual(summary.format, "pptx")
      const layouts = summary.details.layouts as ReadonlyArray<Pptx.LayoutInfo>
      const twoContent = layouts.find((l) => l.name === "Two Content")!
      assert.strictEqual(twoContent.slots.length, 3)

      const docA = yield* Docx.empty.pipe(
        Docx.append([Docx.heading(1, "Plan"), Docx.paragraph("Version 1")]),
        Docx.encode
      )
      const docB = yield* Docx.empty.pipe(
        Docx.append([Docx.heading(1, "Plan"), Docx.paragraph("Version 2")]),
        Docx.encode
      )
      const same = yield* diffBytes(docA, docA, { leftName: "a.docx", rightName: "a.docx" })
      assert.isTrue(same.equal)
      const changed = yield* diffBytes(docA, docB, { leftName: "a.docx", rightName: "b.docx" })
      assert.isFalse(changed.equal)
      assert.strictEqual(changed.added, 1)
      assert.strictEqual(changed.removed, 1)
      assert.include(changed.unified, "-Version 1")
      assert.include(changed.unified, "+Version 2")
    }))

  it.effect("applyPatch validates and applies multi-placeholder PPTX, DOCX, XLSX, and PDF patches", () =>
    Effect.gen(function*() {
      const dir = makeTempDir()
      try {
        Fs.writeFileSync(Path.join(dir, "chart.png"), samplePng)

        // PPTX patch with multi-placeholder table + image from disk + notes + dropSlidesByTitle
        const baseDeck = yield* Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title Only", { title: "Intro {{q}}" }),
            Pptx.slide("Title Only", { title: "Draft" })
          ]),
          Pptx.encode
        )
        const pptxSpec = yield* decodePatchJson(
          JSON.stringify({
            ops: [
              { op: "setMetadata", title: "Q4 Deck", author: "Ops" },
              { op: "replaceText", search: "{{q}}", replacement: "Q4" },
              { op: "dropSlidesByTitle", title: "Draft" },
              {
                op: "addSlide",
                layout: "Two Content",
                title: "Comparison",
                placeholders: {
                  "Left Content": ["Item 1", "Item 2"],
                  "Right Content": {
                    kind: "table",
                    header: true,
                    rows: [["Metric", "Val"], ["ARR", "$2M"]]
                  }
                }
              },
              {
                op: "addSlide",
                layout: "Picture with Caption",
                title: "Visual",
                placeholders: {
                  pic: { kind: "image", path: "chart.png", alt: "Chart", fit: "contain" },
                  body: "Quarterly growth"
                }
              },
              { op: "setNotes", slideIndex: 1, notes: "Opening note" }
            ]
          })
        )
        const patchedDeckRes = yield* applyPatch(baseDeck, pptxSpec, { filename: "deck.pptx", baseDir: dir })
        const reopenedDeck = yield* Pptx.decode(patchedDeckRes.bytes)
        const nodes = Pptx.nodes(reopenedDeck)
        assert.strictEqual(nodes.length, 3)
        assert.strictEqual(nodes[0]!.title, "Intro Q4")
        assert.strictEqual(Pptx.notes(reopenedDeck, nodes[0]!), "Opening note")
        assert.include(nodes[1]!.text, "ARR")
        assert.include(nodes[2]!.text, "Quarterly growth")
        assert.strictEqual(Pptx.metadata(reopenedDeck).title, "Q4 Deck")

        // XLSX patch with formulas, appendRows, insertRows, freezePanes, renameSheet
        const baseWb = yield* Xlsx.empty.pipe(
          Xlsx.addSheet("Raw", [["Item", "Cost"], ["A", 10], ["B", 20]]),
          Xlsx.encode
        )
        const xlsxSpec = yield* decodePatchJson(
          JSON.stringify({
            ops: [
              { op: "renameSheet", from: "Raw", to: "Budget" },
              { op: "appendRows", sheet: "Budget", rows: [["C", 30]] },
              { op: "setCells", sheet: "Budget", cells: { A5: "Total", B5: { formula: "SUM(B2:B4)" } } },
              { op: "freezePanes", sheet: "Budget", rows: 1 },
              { op: "setColumns", sheet: "Budget", columns: { A: 18, B: 12 } }
            ]
          })
        )
        const patchedWbRes = yield* applyPatch(baseWb, xlsxSpec, { filename: "budget.xlsx", baseDir: dir })
        const reopenedWb = yield* Xlsx.decode(patchedWbRes.bytes)
        assert.deepStrictEqual(Xlsx.sheetNames(reopenedWb), ["Budget"])
        assert.strictEqual(Xlsx.rows(reopenedWb, "Budget").length, 5)

        // DOCX patch with setTableCell + appendMarkdown
        const baseDoc = yield* Docx.empty.pipe(
          Docx.append([
            Docx.paragraph("Hello {{who}}"),
            Docx.table([["Key", "Val"], ["Status", "Draft"]], { header: true })
          ]),
          Docx.encode
        )
        const docxSpec = yield* decodePatchJson(
          JSON.stringify({
            ops: [
              { op: "replaceText", search: "{{who}}", replacement: "World" },
              { op: "setTableCell", tableIndex: 0, row: 1, col: 1, text: "Final" },
              { op: "appendMarkdown", markdown: "## Summary\n\nAll green.\n" }
            ]
          })
        )
        const patchedDocRes = yield* applyPatch(baseDoc, docxSpec, { filename: "doc.docx", baseDir: dir })
        const reopenedDoc = yield* Docx.decode(patchedDocRes.bytes)
        const docText = Docx.nodes(reopenedDoc).map((n) => n.text).join("\n")
        assert.include(docText, "Hello World")
        assert.include(docText, "Final")
        assert.include(docText, "All green.")

        // PDF patch with rotate, stamp, dropPages
        const basePdf = yield* Pdf.empty.pipe(
          Pdf.append([Pdf.page([Pdf.paragraph("Page 1")]), Pdf.page([Pdf.paragraph("Page 2")])]),
          Pdf.encode
        )
        const pdfSpec = yield* decodePatchJson(
          JSON.stringify({
            ops: [
              { op: "setMetadata", title: "Stamped" },
              { op: "rotate", degrees: 90, pages: [1] },
              { op: "stamp", text: "CONFIDENTIAL", pages: [1] },
              { op: "dropPages", pages: [2] }
            ]
          })
        )
        const patchedPdfRes = yield* applyPatch(basePdf, pdfSpec, { filename: "doc.pdf", baseDir: dir })
        const reopenedPdf = yield* Pdf.decode(patchedPdfRes.bytes)
        assert.strictEqual(Pdf.pages(reopenedPdf).length, 1)
        assert.strictEqual(Pdf.metadata(reopenedPdf).title, "Stamped")
      } finally {
        Fs.rmSync(dir, { recursive: true, force: true })
      }
    }))

  it.effect("runs the built `office` executable end-to-end across all verbs, templates, and `office run`", () =>
    Effect.gen(function*() {
      const dir = makeTempDir()
      try {
        // 1. detect + inspect + check on existing example artifacts
        const det = runBin(["detect", Path.join(examplesDir, "why-effect.docx"), "--json"])
        assert.strictEqual(det.status, 0, det.stderr)
        assert.strictEqual(JSON.parse(det.stdout).format, "docx")

        const badFile = Path.join(dir, "junk.bin")
        Fs.writeFileSync(badFile, new Uint8Array([0x01, 0x02, 0x03]))
        assert.strictEqual(runBin(["detect", badFile]).status, 1)
        assert.strictEqual(runBin(["check", badFile]).status, 1)

        const okCheck = runBin(["check", Path.join(examplesDir, "fibers.xlsx"), "--json"])
        assert.strictEqual(okCheck.status, 0, okCheck.stderr)
        assert.strictEqual(JSON.parse(okCheck.stdout).ok, true)

        const insp = runBin(["inspect", Path.join(examplesDir, "effect-ui.pptx"), "--json"])
        assert.strictEqual(insp.status, 0, insp.stderr)
        const inspJson = JSON.parse(insp.stdout)
        assert.strictEqual(inspJson.format, "pptx")
        assert.isAtLeast(inspJson.details.layouts.length, 4)

        // 2. read (md, csv, json)
        const csvOut = runBin(["read", Path.join(examplesDir, "fibers.xlsx"), "--format", "csv"])
        assert.strictEqual(csvOut.status, 0, csvOut.stderr)
        assert.isAbove(csvOut.stdout.length, 10)

        // 3. convert (docx -> html + pdf)
        const outHtml = Path.join(dir, "out.html")
        const conv = runBin(["convert", Path.join(examplesDir, "why-effect.docx"), outHtml, "--styled"])
        assert.strictEqual(conv.status, 0, conv.stderr)
        assert.include(Fs.readFileSync(outHtml, "utf8"), "<")

        // 4. replace + diff (--exit-code)
        const replacedDocx = Path.join(dir, "replaced.docx")
        const origDoc = yield* Docx.empty.pipe(Docx.append([Docx.paragraph("Hello {{name}}")]), Docx.encode)
        const srcDocx = Path.join(dir, "src.docx")
        Fs.writeFileSync(srcDocx, origDoc)
        const rep = runBin(["replace", srcDocx, "{{name}}", "Effect", "-o", replacedDocx])
        assert.strictEqual(rep.status, 0, rep.stderr)
        const diffRes = runBin(["diff", srcDocx, replacedDocx, "--exit-code"])
        assert.strictEqual(diffRes.status, 1)
        assert.include(diffRes.stdout, "-Hello {{name}}")
        assert.include(diffRes.stdout, "+Hello Effect")

        // 5. patch via stdin (--spec -)
        const patchedDocx = Path.join(dir, "patched.docx")
        const patchStdin = runBin(
          ["patch", srcDocx, "--spec", "-", "-o", patchedDocx],
          { input: JSON.stringify({ ops: [{ op: "replaceText", search: "{{name}}", replacement: "CLI" }] }) }
        )
        assert.strictEqual(patchStdin.status, 0, patchStdin.stderr)
        const readPatched = runBin(["read", patchedDocx, "--format", "text"])
        assert.include(readPatched.stdout, "Hello CLI")

        // 6. template registry (.potx -> .pptx conversion + patch)
        const potxDeck = Pptx.empty.pipe(Pptx.append([Pptx.slide("Title Only", { title: "Template {{q}}" })]))
        const potxPkg = Opc.setContentType(
          potxDeck.package,
          potxDeck.main,
          "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
        )
        const potxPath = Path.join(dir, "quarterly.potx")
        const potxBytes = yield* Opc.encode(potxPkg)
        Fs.writeFileSync(potxPath, potxBytes)
        const regDir = Path.join(dir, "registry")

        const addRes = runBin(["template", "add", "quarterly", potxPath, "--description", "Q deck", "--dir", regDir])
        assert.strictEqual(addRes.status, 0, addRes.stderr)

        // Reject path-traversal template names
        const badName = runBin(["template", "add", "../escape", potxPath, "--dir", regDir])
        assert.notStrictEqual(badName.status, 0)

        const listRes = runBin(["template", "list", "--json", "--dir", regDir])
        assert.strictEqual(listRes.status, 0, listRes.stderr)
        assert.strictEqual(JSON.parse(listRes.stdout)[0].format, "potx")

        const tplPatch = Path.join(dir, "tpl-patch.json")
        Fs.writeFileSync(
          tplPatch,
          JSON.stringify({ ops: [{ op: "replaceText", search: "{{q}}", replacement: "Q4 2026" }] })
        )
        const outPptx = Path.join(dir, "q4.pptx")
        const newRes = runBin(["template", "new", "quarterly", outPptx, "--patch", tplPatch, "--dir", regDir])
        assert.strictEqual(newRes.status, 0, newRes.stderr)
        const outDetected = yield* Detect.detect(new Uint8Array(Fs.readFileSync(outPptx)))
        assert.deepStrictEqual(Option.map(outDetected, (d) => d.format), Option.some("pptx"))
        const readPptx = runBin(["read", outPptx, "--format", "text"])
        assert.include(readPptx.stdout, "Template Q4 2026")

        const rmRes = runBin(["template", "remove", "quarterly", "--dir", regDir])
        assert.strictEqual(rmRes.status, 0, rmRes.stderr)

        // 7. office run <script.ts> from an isolated temp dir with zero node_modules!
        const scriptPath = Path.join(dir, "generate.ts")
        const generatedDocx = Path.join(dir, "from-script.docx")
        Fs.writeFileSync(
          scriptPath,
          [
            `import { Docx } from "@jpowersdev/effect-office"`,
            `import { Effect } from "effect"`,
            `import * as fs from "node:fs"`,
            `const outPath = process.argv[2]!`,
            `const doc = Docx.empty.pipe(Docx.append([Docx.title("Scripted"), Docx.paragraph("Hello from office run")]))`,
            `const bytes = await Effect.runPromise(Docx.encode(doc))`,
            `fs.writeFileSync(outPath, bytes)`
          ].join("\n")
        )
        const runRes = runBin(["run", scriptPath, generatedDocx], { cwd: dir })
        assert.strictEqual(runRes.status, 0, runRes.stderr)
        const scriptRead = runBin(["read", generatedDocx, "--format", "text"])
        assert.include(scriptRead.stdout, "Hello from office run")

        // 8. office skill prints bundled SKILL.md
        const skillRes = runBin(["skill"])
        assert.strictEqual(skillRes.status, 0, skillRes.stderr)
        assert.include(skillRes.stdout, "name: effect-office")
      } finally {
        Fs.rmSync(dir, { recursive: true, force: true })
      }
    }))
})
