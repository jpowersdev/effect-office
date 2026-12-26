import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import { Detect, Docx, Epub, Odp, Ods, Opc, Pdf, Pptx, Xlsx } from "@jpowersdev/effect-office"
import { applyPatch, decodePatchJson, diffBytes, inspectBytes } from "@jpowersdev/effect-office-cli"
import * as Effect from "effect/Effect"
import * as Exit from "effect/Exit"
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
      assert.strictEqual(twoContent.slots.length, 6)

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
              { op: "setNotes", slideIndex: 1, notes: "Opening note" },
              {
                op: "fillPlaceholders",
                slideIndex: 3,
                title: "Refilled",
                placeholders: {
                  body: "New caption",
                  sldNum: { kind: "slideNumber" },
                  dt: { kind: "date", format: "mmmm yy" }
                }
              }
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
        assert.strictEqual(nodes[2]!.title, "Refilled")
        assert.deepStrictEqual(
          Pptx.placeholders(reopenedDeck, nodes[2]!).map((slot) => [slot.type, slot.content]),
          [["title", "text"], ["pic", "image"], ["body", "text"], ["dt", "text"], ["ftr", "empty"], ["sldNum", "text"]]
        )
        assert.include(nodes[2]!.text, "New caption")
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

  it.effect(
    "runs the built `office` executable end-to-end across all verbs, templates, and `office run`",
    () =>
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

          // render draws PDF pages, numbered when there are several
          const twoPages = yield* Pdf.empty.pipe(
            Pdf.append([Pdf.page([Pdf.paragraph("One")]), Pdf.page([Pdf.paragraph("Two")])]),
            Pdf.encode
          )
          const srcPdf = Path.join(dir, "two.pdf")
          Fs.writeFileSync(srcPdf, twoPages)
          const rendered = runBin(["render", srcPdf, Path.join(dir, "page.png"), "--width", "80"])
          assert.strictEqual(rendered.status, 0, rendered.stderr)
          assert.include(Fs.readFileSync(Path.join(dir, "page-2.png"), "latin1"), "PNG")
          const oneJpeg = runBin(["render", srcPdf, Path.join(dir, "one.jpg"), "--pages", "2", "--dpi", "20"])
          assert.strictEqual(oneJpeg.status, 0, oneJpeg.stderr)
          assert.isTrue(Fs.existsSync(Path.join(dir, "one.jpg")))
          assert.include(
            runBin(["render", srcPdf, Path.join(dir, "x.png"), "--pages", "2-1"]).stderr,
            "Invalid page list"
          )

          // render draws PPTX and ODP slides as SVG, numbered when there are several
          const twoPptx = yield* Pptx.empty.pipe(
            Pptx.append([Pptx.slide("Blank", {}), Pptx.slide("Blank", {})]),
            Pptx.encode
          )
          const srcPptx = Path.join(dir, "two.pptx")
          Fs.writeFileSync(srcPptx, twoPptx)
          const pptxRendered = runBin(["render", srcPptx, Path.join(dir, "slide.svg")])
          assert.strictEqual(pptxRendered.status, 0, pptxRendered.stderr)
          assert.include(Fs.readFileSync(Path.join(dir, "slide-2.svg"), "utf8"), "<svg")
          const onePptxSlide = runBin(["render", srcPptx, Path.join(dir, "only.svg"), "--pages", "2"])
          assert.strictEqual(onePptxSlide.status, 0, onePptxSlide.stderr)
          assert.include(Fs.readFileSync(Path.join(dir, "only.svg"), "utf8"), "<svg")
          assert.include(
            runBin(["render", srcPptx, Path.join(dir, "bad.png")]).stderr,
            "must end in .svg"
          )

          const twoOdp = yield* Odp.empty.pipe(
            Odp.append([Odp.slide({ title: "One" }), Odp.slide({ title: "Two" })]),
            Odp.encode
          )
          const srcOdp = Path.join(dir, "two.odp")
          Fs.writeFileSync(srcOdp, twoOdp)
          const odpRendered = runBin(["render", srcOdp, Path.join(dir, "odp-slide.svg")])
          assert.strictEqual(odpRendered.status, 0, odpRendered.stderr)
          assert.include(Fs.readFileSync(Path.join(dir, "odp-slide-2.svg"), "utf8"), "<svg")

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
      }),
    { timeout: 60_000 }
  )

  it.effect(
    "enforces strict patch validation, PDF safety, and unsupported-field rejection",
    () =>
      Effect.gen(function*() {
        const dir = makeTempDir()
        try {
          // Excess property rejected by Schema
          const badExcess = yield* decodePatchJson(
            JSON.stringify({ ops: [{ op: "rotate", degrees: 90, page: 1 }] })
          ).pipe(Effect.exit)
          assert.isTrue(Exit.isFailure(badExcess))

          // Negative deleteRows count rejected by Schema
          const badNegCount = yield* decodePatchJson(
            JSON.stringify({ ops: [{ op: "deleteRows", sheet: "S", at: 1, count: -1 }] })
          ).pipe(Effect.exit)
          assert.isTrue(Exit.isFailure(badNegCount))

          // Out-of-bounds Word setTableCell rejected
          const docBytes = yield* Docx.empty.pipe(
            Docx.append([Docx.table([["A", "B"]])]),
            Docx.encode
          )
          const badCellSpec = yield* decodePatchJson(
            JSON.stringify({ ops: [{ op: "setTableCell", tableIndex: 0, row: 5, col: 0, text: "X" }] })
          )
          const badCellExit = yield* applyPatch(docBytes, badCellSpec, { filename: "a.docx", baseDir: dir }).pipe(
            Effect.exit
          )
          assert.isTrue(Exit.isFailure(badCellExit))

          // Excel insertRows pushing cells, comments, or merged ranges past 1,048,576 rejected
          const wbBytes = yield* Xlsx.empty.pipe(
            Xlsx.addSheet("Data", [["Header"]]),
            Xlsx.setCells("Data", { A1048576: "Bottom" }),
            Xlsx.encode
          )
          const badInsertSpec = yield* decodePatchJson(
            JSON.stringify({ ops: [{ op: "insertRows", sheet: "Data", at: 1, count: 1 }] })
          )
          const badInsertExit = yield* applyPatch(wbBytes, badInsertSpec, { filename: "b.xlsx", baseDir: dir }).pipe(
            Effect.exit
          )
          assert.isTrue(Exit.isFailure(badInsertExit))

          const wbCommentBytes = yield* Xlsx.empty.pipe(
            Xlsx.addSheet("Data", [["Header"]]),
            Xlsx.setComment("Data", "A1048576", "Edge note"),
            Xlsx.encode
          )
          const badCommentInsert = yield* applyPatch(wbCommentBytes, badInsertSpec, {
            filename: "c.xlsx",
            baseDir: dir
          })
            .pipe(Effect.exit)
          assert.isTrue(Exit.isFailure(badCommentInsert))

          const wbMergeBytes = yield* Xlsx.empty.pipe(
            Xlsx.addSheet("Data", [["Header"]]),
            Xlsx.mergeCells("Data", "A1048576:B1048576"),
            Xlsx.encode
          )
          const badMergeInsert = yield* applyPatch(wbMergeBytes, badInsertSpec, { filename: "m.xlsx", baseDir: dir })
            .pipe(Effect.exit)
          assert.isTrue(Exit.isFailure(badMergeInsert))

          // Excel insertRows rejects unparsed table parts spanning row 1,048,576, rel:id prefixes, and implicit rows
          const tableWb = Xlsx.empty.pipe(Xlsx.addSheet("Data", [["A", "B"]]))
          const [tablePkg] = Opc.addBinary(tableWb.package, "xl/worksheets/sheet1.xml", {
            prefix: "xl/tables/table",
            extension: "xml",
            type: "table",
            contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
            bytes: new TextEncoder().encode(
              `<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1048575:B1048576"><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>`
            )
          })
          const tableWbBytes = yield* Opc.encode(tablePkg)
          const badTableInsert = yield* applyPatch(tableWbBytes, badInsertSpec, { filename: "t.xlsx", baseDir: dir })
            .pipe(Effect.exit)
          assert.isTrue(Exit.isFailure(badTableInsert))

          // Consecutive insertRows on table A1:B1048575 shifts table to A2:B1048576 on op 1 and rejects op 2
          const consecWb = Xlsx.empty.pipe(Xlsx.addSheet("Data", [["A", "B"], ["1", "2"]]))
          const [consecPkg] = Opc.addBinary(consecWb.package, "xl/worksheets/sheet1.xml", {
            prefix: "xl/tables/table",
            extension: "xml",
            type: "table",
            contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
            bytes: new TextEncoder().encode(
              `<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1:B1048575"><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>`
            )
          })
          const consecBytes = yield* Opc.encode(consecPkg)
          const twoInsertsSpec = yield* decodePatchJson(
            JSON.stringify({
              ops: [
                { op: "insertRows", sheet: "Data", at: 1, count: 1 },
                { op: "insertRows", sheet: "Data", at: 1, count: 1 }
              ]
            })
          )
          const consecExit = yield* applyPatch(consecBytes, twoInsertsSpec, { filename: "c2.xlsx", baseDir: dir }).pipe(
            Effect.exit
          )
          assert.isTrue(Exit.isFailure(consecExit))

          // Normal table A1:B3 shifts its table ref to A2:B4 when inserting a row at row 1
          const shiftTblWb = Xlsx.empty.pipe(Xlsx.addSheet("Data", [["A", "B"], ["1", "2"], ["3", "4"]]))
          const [shiftTblPkg] = Opc.addBinary(shiftTblWb.package, "xl/worksheets/sheet1.xml", {
            prefix: "xl/tables/table",
            extension: "xml",
            type: "table",
            contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
            bytes: new TextEncoder().encode(
              `<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/></tableColumns></table>`
            )
          })
          const shiftTblBytes = yield* Opc.encode(shiftTblPkg)
          const shiftedTblRes = yield* applyPatch(shiftTblBytes, badInsertSpec, { filename: "st.xlsx", baseDir: dir })
          const reopenedTblPkg = yield* Opc.decode(shiftedTblRes.bytes)
          const parsedTblPkg = yield* Opc.parseParts(reopenedTblPkg, ["xl/tables/table1.xml"])
          assert.strictEqual(Opc.getXml(parsedTblPkg, "xl/tables/table1.xml")?.attributes.ref, "A2:B4")

          // Implicit formatted row following row 1048575 + alternate rel:id prefix on workbook.xml
          const implWb = Xlsx.empty.pipe(Xlsx.addSheet("Data", [["Header"]]))
          const implXml = new TextEncoder().encode(
            `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1048575"/><row ht="44" customHeight="1"/></sheetData></worksheet>`
          )
          const wbPartBytes = new TextEncoder().encode(
            `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" rel:id="rId1"/></sheets></workbook>`
          )
          const implParts = new Map(implWb.package.parts)
          implParts.set("xl/worksheets/sheet1.xml", { bytes: implXml })
          implParts.set(implWb.main, { bytes: wbPartBytes })
          const implBytes = yield* Opc.encode({ parts: implParts })
          const badImplInsert = yield* applyPatch(implBytes, badInsertSpec, { filename: "imp.xlsx", baseDir: dir })
            .pipe(Effect.exit)
          assert.isTrue(Exit.isFailure(badImplInsert))

          // Zero-page and out-of-range PDF page operations rejected
          const pdfBytes = yield* Pdf.empty.pipe(
            Pdf.append([Pdf.page([Pdf.paragraph("One")]), Pdf.page([Pdf.paragraph("Two")])]),
            Pdf.encode
          )
          for (
            const raw of [
              { ops: [{ op: "keepPages", pages: [99] }] },
              { ops: [{ op: "dropPages", pages: [1, 2] }] },
              { ops: [{ op: "rotate", degrees: 90, pages: [3] }] },
              { ops: [{ op: "stamp", text: "X", pages: [3] }] },
              { ops: [{ op: "setMetadata", description: "Unsupported" }] }
            ]
          ) {
            const spec = yield* decodePatchJson(JSON.stringify(raw))
            const res = yield* applyPatch(pdfBytes, spec, { filename: "p.pdf", baseDir: dir }).pipe(Effect.exit)
            assert.isTrue(Exit.isFailure(res), `expected failure for ${JSON.stringify(raw)}`)
          }

          // Passing --password on an unencrypted PDF (even one containing literal `/Encrypt 12 0 R` in metadata/text) succeeds
          const decoyPdfBytes = yield* Pdf.empty.pipe(
            Pdf.setMetadata({ title: "PDF reference: /Encrypt 12 0 R" }),
            Pdf.append([Pdf.page([Pdf.paragraph("Literal /Encrypt 12 0 R text")])]),
            Pdf.encode
          )
          const plainMetaSpec = yield* decodePatchJson(JSON.stringify({ ops: [{ op: "setMetadata", title: "Plain" }] }))
          const plainWithPw = yield* applyPatch(decoyPdfBytes, plainMetaSpec, {
            filename: "p.pdf",
            password: "ignored",
            baseDir: dir
          })
          assert.strictEqual(plainWithPw.format, "pdf")

          // Encrypted PDF fixture refused without --allow-decrypt, refused with --in-place or same -o, allowed to new file
          const encryptedFixture = Path.resolve(
            import.meta.dirname,
            "../../effect-office/test/fixtures/foreign/pdflib-encrypted.pdf"
          )
          const encCopy = Path.join(dir, "enc.pdf")
          Fs.copyFileSync(encryptedFixture, encCopy)
          const specFile = Path.join(dir, "meta.json")
          Fs.writeFileSync(specFile, JSON.stringify({ ops: [{ op: "setMetadata", title: "Decrypted Copy" }] }))
          const decOut = Path.join(dir, "dec.pdf")

          assert.notStrictEqual(
            runBin(["patch", encCopy, "--spec", specFile, "--password", "1234", "-o", decOut]).status,
            0
          )
          assert.notStrictEqual(
            runBin(["patch", encCopy, "--spec", specFile, "--password", "1234", "--allow-decrypt", "-i"]).status,
            0
          )
          assert.notStrictEqual(
            runBin(["patch", encCopy, "--spec", specFile, "--password", "1234", "--allow-decrypt", "-o", encCopy])
              .status,
            0
          )
          const origDir = Path.join(dir, "orig-pdf")
          const origSub = Path.join(origDir, "sub")
          Fs.mkdirSync(origSub, { recursive: true })
          const aliasDir = Path.join(dir, "alias-pdf")
          Fs.symlinkSync(origDir, aliasDir)
          const nestedLink = Path.join(dir, "nested-sub")
          Fs.symlinkSync(origSub, nestedLink)
          const encInOrig = Path.join(origDir, "enc.pdf")
          Fs.copyFileSync(encryptedFixture, encInOrig)
          const encViaAlias = Path.join(aliasDir, "enc.pdf")
          assert.notStrictEqual(
            runBin(["patch", encInOrig, "--spec", specFile, "--password", "1234", "--allow-decrypt", "-o", encViaAlias])
              .status,
            0
          )
          // Symlinked parent traversal `nested-sub/../enc.pdf` must also be recognized as the same file in both directions
          const encViaNestedParent = `${nestedLink}/../enc.pdf`
          assert.notStrictEqual(
            runBin([
              "patch",
              encViaNestedParent,
              "--spec",
              specFile,
              "--password",
              "1234",
              "--allow-decrypt",
              "-o",
              encInOrig
            ]).status,
            0
          )
          assert.notStrictEqual(
            runBin([
              "patch",
              encInOrig,
              "--spec",
              specFile,
              "--password",
              "1234",
              "--allow-decrypt",
              "-o",
              encViaNestedParent
            ]).status,
            0
          )

          // Double-symlink traversal: nested/../enc.pdf -> -o y/../orig-pdf/enc.pdf writes to elsewhere/orig-pdf/enc.pdf, leaving orig-pdf/enc.pdf untouched
          const origEncBefore = Fs.readFileSync(encInOrig)
          const elsewhereDeep = Path.join(dir, "elsewhere", "deep")
          Fs.mkdirSync(elsewhereDeep, { recursive: true })
          const yLink = Path.join(dir, "y")
          Fs.symlinkSync(elsewhereDeep, yLink)
          const dblOut = `${yLink}/../orig-pdf/enc.pdf`
          const dblRes = runBin([
            "patch",
            encViaNestedParent,
            "--spec",
            specFile,
            "--password",
            "1234",
            "--allow-decrypt",
            "-o",
            dblOut
          ])
          assert.strictEqual(dblRes.status, 0, dblRes.stderr)
          assert.isTrue(Fs.existsSync(Path.join(dir, "elsewhere", "orig-pdf", "enc.pdf")))
          assert.deepStrictEqual(Fs.readFileSync(encInOrig), origEncBefore)

          // Reverse case: nested/../enc.pdf -> -o <dir>/distinct-enc.pdf succeeds (different real file)
          const cwdDistinct = Path.join(dir, "distinct-enc.pdf")
          const revRes = runBin([
            "patch",
            encViaNestedParent,
            "--spec",
            specFile,
            "--password",
            "1234",
            "--allow-decrypt",
            "-o",
            cwdDistinct
          ])
          assert.strictEqual(revRes.status, 0, revRes.stderr)
          assert.isTrue(Fs.existsSync(cwdDistinct))
          assert.deepStrictEqual(Fs.readFileSync(encInOrig), origEncBefore)

          // POSIX backslash filename symlink (`a\b.pdf` -> enc.pdf) must still be recognized as same file
          if (Path.sep === "/") {
            const bsLink = Path.join(dir, "a\\b.pdf")
            Fs.symlinkSync(encInOrig, bsLink)
            assert.notStrictEqual(
              runBin([
                "patch",
                bsLink,
                "--spec",
                specFile,
                "--password",
                "1234",
                "--allow-decrypt",
                "-o",
                encInOrig
              ]).status,
              0
            )
            assert.deepStrictEqual(Fs.readFileSync(encInOrig), origEncBefore)
          }

          // Invalid `..` traversal through a regular file or missing dir must fail without overwriting unrelated files
          const plainPdfPath = Path.join(dir, "plain.pdf")
          Fs.writeFileSync(plainPdfPath, pdfBytes)
          const regularFile = Path.join(dir, "regular")
          Fs.writeFileSync(regularFile, "not a dir")
          const innocentFile = Path.join(dir, "innocent.pdf")
          Fs.writeFileSync(innocentFile, "unchanged")
          const badFileLink = Path.join(dir, "badlink")
          Fs.symlinkSync("regular/../innocent.pdf", badFileLink)
          assert.notStrictEqual(runBin(["patch", plainPdfPath, "--spec", specFile, "-o", badFileLink]).status, 0)
          assert.strictEqual(Fs.readFileSync(innocentFile, "utf8"), "unchanged")
          assert.notStrictEqual(
            runBin(["patch", plainPdfPath, "--spec", specFile, "-o", `${dir}/missing/../innocent.pdf`]).status,
            0
          )
          assert.strictEqual(Fs.readFileSync(innocentFile, "utf8"), "unchanged")

          const allowed = runBin([
            "patch",
            encCopy,
            "--spec",
            specFile,
            "--password",
            "1234",
            "--allow-decrypt",
            "-o",
            decOut
          ])
          assert.strictEqual(allowed.status, 0, allowed.stderr)
          assert.isTrue(Fs.existsSync(decOut))
          const reopenedDec = yield* Pdf.decode(new Uint8Array(Fs.readFileSync(decOut)))
          assert.strictEqual(Pdf.metadata(reopenedDec).title, "Decrypted Copy")

          // Unsupported EPUB metadata and ODP slide layout fields rejected
          const epubBytes = yield* Epub.empty.pipe(Epub.encode)
          const epubSpec = yield* decodePatchJson(JSON.stringify({ ops: [{ op: "setMetadata", subject: "Nope" }] }))
          const epubExit = yield* applyPatch(epubBytes, epubSpec, { filename: "b.epub", baseDir: dir }).pipe(
            Effect.exit
          )
          assert.isTrue(Exit.isFailure(epubExit))

          const odpBytes = yield* Odp.empty.pipe(Odp.encode)
          const odpSpec = yield* decodePatchJson(
            JSON.stringify({ ops: [{ op: "addSlide", title: "S", layout: "Two Content" }] })
          )
          const odpExit = yield* applyPatch(odpBytes, odpSpec, { filename: "d.odp", baseDir: dir }).pipe(Effect.exit)
          assert.isTrue(Exit.isFailure(odpExit))
        } finally {
          Fs.rmSync(dir, { recursive: true, force: true })
        }
      }),
    { timeout: 60_000 }
  )

  it.effect(
    "handles office run flags/exit codes/CJS and diff formulas/large piped JSON",
    () =>
      Effect.gen(function*() {
        const dir = makeTempDir()
        try {
          // 1. office run: forwards flags without `--`, preserves exit codes & signal codes, resolves CJS require()
          const flagScript = Path.join(dir, "flags.ts")
          Fs.writeFileSync(
            flagScript,
            `process.stdout.write(JSON.stringify(process.argv.slice(2))); process.exit(37);`
          )
          const flagRun = runBin(["run", flagScript, "--out", "x.docx", "-v", "--help"], { cwd: dir })
          assert.strictEqual(flagRun.status, 37)
          assert.deepStrictEqual(JSON.parse(flagRun.stdout), ["--out", "x.docx", "-v", "--help"])

          const sigScript = Path.join(dir, "sig.ts")
          Fs.writeFileSync(sigScript, `process.kill(process.pid, "SIGKILL");`)
          const sigRun = runBin(["run", sigScript], { cwd: dir })
          assert.strictEqual(sigRun.status, 128 + Os.constants.signals.SIGKILL)
          assert.notInclude(sigRun.stderr, "PlatformError")

          const cjsScript = Path.join(dir, "cjs-test.cjs")
          Fs.writeFileSync(
            cjsScript,
            [
              `const { Docx } = require("@jpowersdev/effect-office");`,
              `const Effect = require("effect/Effect");`,
              `Effect.runPromise(Docx.encode(Docx.empty)).then((b) => console.log("cjs:" + b.byteLength));`
            ].join("\n")
          )
          const cjsRun = runBin(["run", cjsScript], { cwd: dir })
          assert.strictEqual(cjsRun.status, 0, cjsRun.stderr)
          assert.match(cjsRun.stdout, /^cjs:\d+/m)

          // 2. diff catches uncached Excel formulas, vCard phone changes, iCal locations, empty-file hunks, and large piped JSON
          const wb1 = yield* Xlsx.empty.pipe(
            Xlsx.addSheet("S", [[Xlsx.formula("1+1")]]),
            Xlsx.encode
          )
          const wb2 = yield* Xlsx.empty.pipe(
            Xlsx.addSheet("S", [[Xlsx.formula("9+9")]]),
            Xlsx.encode
          )
          const fDiff = yield* diffBytes(wb1, wb2, { leftName: "a.xlsx", rightName: "b.xlsx" })
          assert.isFalse(fDiff.equal)
          assert.include(fDiff.unified, "-A1=1+1")
          assert.include(fDiff.unified, "+A1=9+9")

          // ODS formula diff uses 1-based R1C1 coordinates
          const ods1 = yield* Ods.empty.pipe(Ods.addSheet("S", [[Ods.formula("=1+1")]]), Ods.encode)
          const ods2 = yield* Ods.empty.pipe(Ods.addSheet("S", [[Ods.formula("=2+2")]]), Ods.encode)
          const odsDiff = yield* diffBytes(ods1, ods2, { leftName: "a.ods", rightName: "b.ods" })
          assert.include(odsDiff.unified, "-R1C1=")
          assert.include(odsDiff.unified, "+R1C1=")

          // Plain-text diff preserves trailing spaces on the final line
          const spA = Path.join(dir, "sp-a.xlsx")
          const spB = Path.join(dir, "sp-b.xlsx")
          const spABytes = yield* Xlsx.empty.pipe(Xlsx.addSheet("S", [["abc"]]), Xlsx.encode)
          const spBBytes = yield* Xlsx.empty.pipe(Xlsx.addSheet("S", [["abc  "]]), Xlsx.encode)
          Fs.writeFileSync(spA, spABytes)
          Fs.writeFileSync(spB, spBBytes)
          const spDiffRes = runBin(["diff", spA, spB])
          assert.strictEqual(spDiffRes.status, 0, spDiffRes.stderr)
          assert.include(spDiffRes.stdout, "-abc\n")
          assert.include(spDiffRes.stdout, "+abc  \n")

          const v1 = new TextEncoder().encode("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Ada\r\nTEL:111\r\nEND:VCARD\r\n")
          const v2 = new TextEncoder().encode("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Ada\r\nTEL:222\r\nEND:VCARD\r\n")
          assert.isFalse((yield* diffBytes(v1, v2, { leftName: "a.vcf", rightName: "b.vcf" })).equal)

          const c1 = new TextEncoder().encode(
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\nBEGIN:VEVENT\r\nUID:1\r\nSUMMARY:Sync\r\nLOCATION:Room A\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"
          )
          const c2 = new TextEncoder().encode(
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\nBEGIN:VEVENT\r\nUID:1\r\nSUMMARY:Sync\r\nLOCATION:Room B\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"
          )
          assert.isFalse((yield* diffBytes(c1, c2, { leftName: "a.ics", rightName: "b.ics" })).equal)

          const emptyMd = new TextEncoder().encode("")
          const nonEmptyMd = new TextEncoder().encode("- one\n- two\n")
          const emptyDiff = yield* diffBytes(emptyMd, nonEmptyMd, { leftName: "a.md", rightName: "b.md" })
          assert.include(emptyDiff.unified, "@@ -0,0 +1,2 @@")

          // Large piped JSON diff (> 128 KiB) must not truncate on exit code 1
          const bigA = Path.join(dir, "big-a.md")
          const bigB = Path.join(dir, "big-b.md")
          Fs.writeFileSync(
            bigA,
            Array.from({ length: 1500 }, (_, i) => `old line ${i} ${"a".repeat(60)}`).join("\n") + "\n"
          )
          Fs.writeFileSync(
            bigB,
            Array.from({ length: 1500 }, (_, i) => `new line ${i} ${"b".repeat(60)}`).join("\n") + "\n"
          )
          const bigDiffRes = runBin(["diff", bigA, bigB, "--json", "--exit-code"])
          assert.strictEqual(bigDiffRes.status, 1)
          assert.isAbove(bigDiffRes.stdout.length, 150_000)
          const parsedBigDiff = JSON.parse(bigDiffRes.stdout)
          assert.strictEqual(parsedBigDiff.equal, false)
        } finally {
          Fs.rmSync(dir, { recursive: true, force: true })
        }
      }),
    { timeout: 60_000 }
  )

  it.effect(
    "handles read CSV/JSON edge cases, check detect-only, mutually exclusive flags, and symlink in-place edits",
    () =>
      Effect.gen(function*() {
        const dir = makeTempDir()
        try {
          const c1 = new TextEncoder().encode(
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\nBEGIN:VEVENT\r\nUID:1\r\nSUMMARY:Sync\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"
          )
          // 1. read: CSV trailing spaces preserved, CSV rejected on ics, JSON compacts Uint8Array images, missing sheet clean error
          const trailWb = Path.join(dir, "trail.xlsx")
          const trailBytes = yield* Xlsx.empty.pipe(Xlsx.addSheet("S", [["A ", "B"]]), Xlsx.encode)
          Fs.writeFileSync(trailWb, trailBytes)
          const trailCsv = runBin(["read", trailWb, "--format", "csv"])
          assert.strictEqual(trailCsv.status, 0, trailCsv.stderr)
          assert.strictEqual(trailCsv.stdout, "A ,B\n")

          const badSheet = runBin(["read", trailWb, "--format", "csv", "--sheet", "Nope"])
          assert.strictEqual(badSheet.status, 1)
          assert.include(badSheet.stderr, "office:")
          assert.notInclude(badSheet.stderr, "at ")

          const icsPath = Path.join(dir, "cal.ics")
          Fs.writeFileSync(icsPath, c1)
          const icsCsv = runBin(["read", icsPath, "--format", "csv"])
          assert.strictEqual(icsCsv.status, 1)

          const imgDoc = Path.join(dir, "img.docx")
          const imgBytes = yield* Docx.empty.pipe(Docx.append([Docx.image(samplePng, { alt: "dot" })]), Docx.encode)
          Fs.writeFileSync(imgDoc, imgBytes)
          const imgJson = runBin(["read", imgDoc, "--format", "json"])
          assert.strictEqual(imgJson.status, 0, imgJson.stderr)
          assert.include(imgJson.stdout, "\"_type\": \"Uint8Array\"")

          // 4. check: rejects detect-only RTF, emits JSON on missing file
          const rtfPath = Path.join(dir, "note.rtf")
          Fs.writeFileSync(rtfPath, "{\\rtf1\\ansi Hello}")
          const rtfCheck = runBin(["check", rtfPath, "--json"])
          assert.strictEqual(rtfCheck.status, 1)
          assert.strictEqual(JSON.parse(rtfCheck.stdout).ok, false)

          const missingCheck = runBin(["check", Path.join(dir, "missing.docx"), "--json"])
          assert.strictEqual(missingCheck.status, 1)
          assert.strictEqual(JSON.parse(missingCheck.stdout).ok, false)

          // 5. mutually exclusive -o and -i rejected, and in-place writes preserve 0600 permissions
          const dPath = Path.join(dir, "m.docx")
          const mBytes = yield* Docx.empty.pipe(Docx.append([Docx.paragraph("hi")]), Docx.encode)
          Fs.writeFileSync(dPath, mBytes, { mode: 0o600 })
          Fs.chmodSync(dPath, 0o600)
          assert.strictEqual(runBin(["replace", dPath, "hi", "bye", "-o", Path.join(dir, "o.docx"), "-i"]).status, 1)
          assert.strictEqual(
            runBin(["patch", dPath, "--spec", "-", "-o", Path.join(dir, "o.docx"), "-i"], {
              input: JSON.stringify({ ops: [] })
            }).status,
            1
          )
          const inPlaceRes = runBin(["replace", dPath, "hi", "bye", "-i"])
          assert.strictEqual(inPlaceRes.status, 0, inPlaceRes.stderr)
          assert.strictEqual(Fs.statSync(dPath).mode & 0o777, 0o600)

          // In-place edit through a symlink updates the real target and preserves the symlink
          const symTargetDir = Path.join(dir, "sym-target")
          Fs.mkdirSync(symTargetDir, { recursive: true })
          const realDoc = Path.join(symTargetDir, "real.docx")
          Fs.writeFileSync(realDoc, mBytes)
          const symDoc = Path.join(dir, "link.docx")
          Fs.symlinkSync(realDoc, symDoc)
          const symReplace = runBin(["replace", symDoc, "hi", "symlink-ok", "-i"])
          assert.strictEqual(symReplace.status, 0, symReplace.stderr)
          assert.isTrue(Fs.lstatSync(symDoc).isSymbolicLink())
          const realAfter = runBin(["read", realDoc, "--format", "text"])
          assert.include(realAfter.stdout, "symlink-ok")
        } finally {
          Fs.rmSync(dir, { recursive: true, force: true })
        }
      }),
    { timeout: 60_000 }
  )

  it.effect(
    "enforces template safety, post-patch format checks, and broken-entry removal",
    () =>
      Effect.gen(function*() {
        const dir = makeTempDir()
        try {
          // 6. template safety: prototype names, stale file cleanup, exact extension match, symlinked files/ containment
          const regDir = Path.join(dir, "safe-reg")
          const docxTpl = Path.join(dir, "tpl.docx")
          const docxTplBytes = yield* Docx.empty.pipe(Docx.append([Docx.paragraph("Doc")]), Docx.encode)
          Fs.writeFileSync(docxTpl, docxTplBytes)
          const xlsxTpl = Path.join(dir, "tpl.xlsx")
          const xlsxTplBytes = yield* Xlsx.empty.pipe(Xlsx.addSheet("S", [["1"]]), Xlsx.encode)
          Fs.writeFileSync(xlsxTpl, xlsxTplBytes)

          assert.strictEqual(runBin(["template", "inspect", "constructor", "--dir", regDir]).status, 1)
          assert.strictEqual(runBin(["template", "add", "constructor", docxTpl, "--dir", regDir]).status, 0)
          assert.strictEqual(runBin(["template", "inspect", "constructor", "--dir", regDir]).status, 0)
          assert.strictEqual(
            runBin(["template", "new", "constructor", Path.join(dir, "wrong.dotx"), "--dir", regDir]).status,
            1
          )
          // Re-add same name with different format cleans up old .docx file
          assert.strictEqual(runBin(["template", "add", "constructor", xlsxTpl, "--dir", regDir]).status, 0)
          assert.isFalse(Fs.existsSync(Path.join(regDir, "files", "constructor.docx")))
          assert.isTrue(Fs.existsSync(Path.join(regDir, "files", "constructor.xlsx")))

          // Mismatched output extensions rejected (including same-family .xlsm for .xlsx)
          assert.strictEqual(
            runBin(["template", "new", "constructor", Path.join(dir, "wrong.pptx"), "--dir", regDir]).status,
            1
          )
          assert.strictEqual(
            runBin(["template", "new", "constructor", Path.join(dir, "wrong.xlsm"), "--dir", regDir]).status,
            1
          )
          assert.strictEqual(
            runBin(["template", "new", "constructor", Path.join(dir, "wrong.pdf"), "--dir", regDir]).status,
            1
          )

          // Template with post-patch format conversion (.xlsm + asWorkbook -> .xlsx allowed, .xlsm rejected)
          const xlsmWb = Xlsx.empty.pipe(Xlsx.addSheet("S", [["1"]]))
          const xlsmPkg = Opc.setContentType(
            xlsmWb.package,
            xlsmWb.main,
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
          )
          const xlsmTpl = Path.join(dir, "macro.xlsm")
          const xlsmBytes = yield* Opc.encode(xlsmPkg)
          Fs.writeFileSync(xlsmTpl, xlsmBytes)
          assert.strictEqual(runBin(["template", "add", "macro", xlsmTpl, "--dir", regDir]).status, 0)
          const asWbPatch = Path.join(dir, "as-wb.json")
          Fs.writeFileSync(asWbPatch, JSON.stringify({ ops: [{ op: "asWorkbook" }] }))
          assert.strictEqual(
            runBin(["template", "new", "macro", Path.join(dir, "conv.xlsm"), "--patch", asWbPatch, "--dir", regDir])
              .status,
            1
          )
          const convXlsx = Path.join(dir, "conv.xlsx")
          const convOk = runBin(["template", "new", "macro", convXlsx, "--patch", asWbPatch, "--dir", regDir])
          assert.strictEqual(convOk.status, 0, convOk.stderr)

          // Broken entry (stored file deleted) can still be removed from the manifest
          Fs.rmSync(Path.join(regDir, "files", "macro.xlsm"))
          assert.strictEqual(runBin(["template", "remove", "macro", "--dir", regDir]).status, 0)

          // Symlinked registry/files directory refused on inspect, and remove drops manifest entry without deleting external file
          const extDir = Path.join(dir, "external-files")
          Fs.mkdirSync(extDir, { recursive: true })
          const extFile = Path.join(extDir, "constructor.xlsx")
          Fs.copyFileSync(Path.join(regDir, "files", "constructor.xlsx"), extFile)
          Fs.rmSync(Path.join(regDir, "files"), { recursive: true, force: true })
          Fs.symlinkSync(extDir, Path.join(regDir, "files"))
          assert.strictEqual(runBin(["template", "inspect", "constructor", "--dir", regDir]).status, 1)
          assert.strictEqual(runBin(["template", "remove", "constructor", "--dir", regDir]).status, 0)
          assert.isTrue(Fs.existsSync(extFile))

          // Tampered registry pointing outside files/ refused on inspect, and remove drops manifest entry without deleting outside file
          Fs.unlinkSync(Path.join(regDir, "files"))
          Fs.mkdirSync(Path.join(regDir, "files"), { recursive: true })
          assert.strictEqual(runBin(["template", "add", "tampered", xlsxTpl, "--dir", regDir]).status, 0)
          const outsideVictim = Path.join(dir, "victim.txt")
          Fs.writeFileSync(outsideVictim, "precious")
          const regFile = Path.join(regDir, "registry.json")
          const regObj = JSON.parse(Fs.readFileSync(regFile, "utf8"))
          regObj.templates.tampered.file = "../victim.txt"
          Fs.writeFileSync(regFile, JSON.stringify(regObj))
          assert.strictEqual(runBin(["template", "inspect", "tampered", "--dir", regDir]).status, 1)
          assert.strictEqual(runBin(["template", "remove", "tampered", "--dir", regDir]).status, 0)
          assert.isTrue(Fs.existsSync(outsideVictim))

          // Symlinked registry.json manifest must be refused and never overwrite the external target
          assert.strictEqual(runBin(["template", "add", "symreg", xlsxTpl, "--dir", regDir]).status, 0)
          const extManifest = Path.join(dir, "external-manifest.json")
          Fs.renameSync(regFile, extManifest)
          const extManifestBefore = Fs.readFileSync(extManifest, "utf8")
          Fs.symlinkSync(extManifest, regFile)
          assert.strictEqual(runBin(["template", "remove", "symreg", "--dir", regDir]).status, 1)
          assert.strictEqual(Fs.readFileSync(extManifest, "utf8"), extManifestBefore)
        } finally {
          Fs.rmSync(dir, { recursive: true, force: true })
        }
      }),
    { timeout: 60_000 }
  )

  it.effect("patch addSlide supports PowerPoint reveal/animations and rejects them on ODP", () =>
    Effect.gen(function*() {
      const deckBytes = yield* Pptx.encode(Pptx.empty)
      const patched = yield* applyPatch(
        deckBytes,
        {
          ops: [
            {
              op: "addSlide",
              layout: "Title and Content",
              title: "Click Bullets",
              body: ["Bullet 1", "Bullet 2", "Bullet 3"],
              reveal: "by-paragraph"
            },
            {
              op: "addSlide",
              layout: "Two Content",
              title: "Custom Order",
              placeholders: {
                "Left Content": ["Step A", "Step B"],
                "Right Content": ["Summary"]
              },
              animations: [
                { target: "Left Content", byParagraph: true, effect: "flyIn", durationMs: 350 },
                { target: "Right Content", effect: "fade", trigger: "afterPrevious" }
              ]
            }
          ]
        },
        { baseDir: process.cwd() }
      )
      const inspected = yield* inspectBytes(patched.bytes, { filename: "animated.pptx" })
      const slides = inspected.details.slides as ReadonlyArray<{ readonly title?: string; readonly animations: number }>
      assert.strictEqual(slides.length, 2)
      assert.strictEqual(slides[0]!.animations, 3)
      assert.strictEqual(slides[1]!.animations, 3)

      const decoded = yield* Pptx.decode(patched.bytes)
      const nodes = Pptx.nodes(decoded)
      assert.deepStrictEqual(
        Pptx.animations(decoded, nodes[0]!).map((a) => a.paragraphRange?.start),
        [0, 1, 2]
      )
      assert.deepStrictEqual(
        Pptx.animations(decoded, nodes[1]!).map((a) => [a.shapeName, a.effect, a.trigger]),
        [
          ["Left Content", "flyIn", "click"],
          ["Left Content", "flyIn", "click"],
          ["Right Content", "fade", "afterPrevious"]
        ]
      )

      const odpBytes = yield* Odp.encode(Odp.empty)
      const odpRevealErr = yield* applyPatch(
        odpBytes,
        { ops: [{ op: "addSlide", title: "Nope", body: ["A"], reveal: "by-paragraph" }] },
        { baseDir: process.cwd() }
      ).pipe(Effect.flip)
      assert.include(odpRevealErr.message, "reveal")

      const odpAnimErr = yield* applyPatch(
        odpBytes,
        { ops: [{ op: "addSlide", title: "Nope", body: ["A"], animations: [{ target: "body" }] }] },
        { baseDir: process.cwd() }
      ).pipe(Effect.flip)
      assert.include(odpAnimErr.message, "animations")

      // Strict JSON schema decoding for reveal and animations
      const decodedSpec = yield* decodePatchJson(
        JSON.stringify({
          ops: [{
            op: "addSlide",
            layout: "Title and Content",
            body: ["A"],
            animations: [{ target: "body", effect: "flyIn", trigger: "click", byParagraph: true, fromParagraph: 0 }]
          }]
        })
      )
      assert.strictEqual(decodedSpec.ops.length, 1)

      const excessErr = yield* decodePatchJson(
        JSON.stringify({
          ops: [{ op: "addSlide", animations: [{ target: "body", unknownField: true }] }]
        })
      ).pipe(Effect.flip)
      assert.include(excessErr.message, "Invalid patch specification")

      const badEnumErr = yield* decodePatchJson(
        JSON.stringify({
          ops: [{ op: "addSlide", reveal: "invalid-preset" }]
        })
      ).pipe(Effect.flip)
      assert.include(badEnumErr.message, "Invalid patch specification")
    }))
})
