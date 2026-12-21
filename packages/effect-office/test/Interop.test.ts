import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as ChildProcess from "node:child_process"
import * as Fs from "node:fs"
import * as Os from "node:os"
import * as Path from "node:path"
import * as Convert from "../src/Convert.ts"
import * as Detect from "../src/Detect.ts"
import * as Docx from "../src/Docx.ts"
import * as Eml from "../src/Eml.ts"
import * as Epub from "../src/Epub.ts"
import * as Ical from "../src/Ical.ts"
import { aesCbcEncryptNoPad, computeR6Hash } from "../src/internal/pdfCrypto.ts"
import {
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  pdfString,
  type PdfValue,
  writePdf
} from "../src/internal/pdfObjects.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Mbox from "../src/Mbox.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Vcard from "../src/Vcard.ts"
import * as Xlsx from "../src/Xlsx.ts"

const hasTool = (cmd: string): boolean => {
  const res = ChildProcess.spawnSync(cmd, ["--version"], { stdio: "ignore" })
  return res.error === undefined
}

const withTempDir = <A, E, R>(
  use: (dir: string) => Effect.Effect<A, E, R>
): Effect.Effect<A, E, R> =>
  Effect.acquireUseRelease(
    Effect.sync(() => Fs.mkdtempSync(Path.join(Os.tmpdir(), "effect-office-interop-"))),
    use,
    (dir) => Effect.sync(() => Fs.rmSync(dir, { recursive: true, force: true }))
  )

const richMarkdown = [
  "---",
  "title: Outbound Interop Check",
  "author: Effect Office",
  "---",
  "",
  "# Quarterly Report",
  "",
  "Revenue grew **24%** with *steady* margins and `zero` regressions.",
  "",
  "> Key takeaway for stakeholders.",
  "",
  "- Item alpha",
  "- Item beta",
  "",
  "| Region | Revenue |",
  "| --- | ---: |",
  "| North | 1200 |",
  "| South | 980 |",
  ""
].join("\n")

it.effect("validates all generated ZIP archives (CRC, strict XML, and uncompressed mimetype) via Python stdlib", () =>
  Effect.gen(function*() {
    if (!hasTool("python3")) return
    const md = Markdown.decodeString(richMarkdown)
    const docxBytes = yield* md.pipe(Convert.markdownToDocx, Docx.encode)
    const xlsxBytes = yield* Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [["Item", "Qty"], ["Widgets", 42], ["Gadgets", 7]]),
      Xlsx.encode
    )
    const pptxBytes = yield* Pptx.empty.pipe(
      Pptx.append([
        Pptx.slide("Title and Content", {
          title: "Deck Check",
          body: ["Point one", "Point two"],
          shapes: [Pptx.table({ x: 1, y: 4, width: 8, height: 1.5, header: true }, [["K", "V"], ["A", "1"]])]
        })
      ]),
      Pptx.encode
    )
    const odtBytes = yield* md.pipe(Convert.markdownToOdt, Odt.encode)
    const odsBytes = yield* Ods.empty.pipe(Ods.addSheet("Sheet1", [["A", "B"], ["x", 1]]), Ods.encode)
    const odpBytes = yield* Odp.empty.pipe(Odp.append([Odp.slide({ title: "Slide 1", body: ["Hello"] })]), Odp.encode)
    const epubBytes = yield* md.pipe(Convert.markdownToEpub, Epub.encode)

    const files: ReadonlyArray<readonly [string, Uint8Array, string | null]> = [
      ["out.docx", docxBytes, null],
      ["out.xlsx", xlsxBytes, null],
      ["out.pptx", pptxBytes, null],
      ["out.odt", odtBytes, "application/vnd.oasis.opendocument.text"],
      ["out.ods", odsBytes, "application/vnd.oasis.opendocument.spreadsheet"],
      ["out.odp", odpBytes, "application/vnd.oasis.opendocument.presentation"],
      ["out.epub", epubBytes, "application/epub+zip"]
    ]

    yield* withTempDir((dir) =>
      Effect.sync(() => {
        for (const [name, data] of files) Fs.writeFileSync(Path.join(dir, name), data)
        const script = [
          "import json, sys, zipfile, xml.etree.ElementTree as ET",
          "specs = json.loads(sys.argv[1])",
          "for path, expected_mime in specs:",
          "  with zipfile.ZipFile(path, 'r') as zf:",
          "    bad = zf.testzip()",
          "    assert bad is None, f'{path}: corrupt zip entry {bad}'",
          "    infos = zf.infolist()",
          "    if expected_mime is not None:",
          "      assert infos[0].filename == 'mimetype', f'{path}: mimetype not first ({infos[0].filename})'",
          "      assert infos[0].compress_type == zipfile.ZIP_STORED, f'{path}: mimetype compressed'",
          "      assert zf.read('mimetype').decode('utf-8') == expected_mime, f'{path}: wrong mimetype'",
          "    for info in infos:",
          "      if info.filename.endswith(('.xml', '.rels', '.opf', '.xhtml')):",
          "        ET.fromstring(zf.read(info.filename))",
          "print('ALL_ZIP_XML_OK')"
        ].join("\n")
        const payload = JSON.stringify(files.map(([name, , mime]) => [Path.join(dir, name), mime]))
        const res = ChildProcess.spawnSync("python3", ["-c", script, payload], { encoding: "utf8" })
        assert.strictEqual(res.status, 0, res.stderr || res.stdout)
        assert.isTrue(Str.includes("ALL_ZIP_XML_OK")(res.stdout))
      })
    )
  }))

it.effect("validates generated EML and MBOX against Python stdlib email & mailbox parsers", () =>
  Effect.gen(function*() {
    if (!hasTool("python3")) return
    const attachmentBytes = new TextEncoder().encode("binary-attachment-payload-12345")
    const email1 = Eml.make({
      from: { name: "Ada Lovelace", email: "ada@example.com" },
      to: [{ name: "Grace Hopper", email: "grace@example.com" }],
      subject: "Café Report €100",
      date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
      text: "Hello team!\nFrom the desk of Ada.\n>From already quoted.",
      html: "<p>Hello <strong>team</strong>!</p>",
      attachments: [{ filename: "data.bin", contentType: "application/octet-stream", bytes: attachmentBytes }]
    })
    const email2 = Eml.make({
      from: "grace@example.com",
      to: "ada@example.com",
      subject: "Re: Café Report €100",
      date: DateTime.makeUnsafe("2026-05-01T18:00:00Z"),
      text: "Confirmed!"
    })
    const emlBytes = yield* Eml.encode(email1)
    const mboxBytes = yield* Mbox.encode([email1, email2])

    yield* withTempDir((dir) =>
      Effect.sync(() => {
        const emlPath = Path.join(dir, "msg.eml")
        const mboxPath = Path.join(dir, "archive.mbox")
        Fs.writeFileSync(emlPath, emlBytes)
        Fs.writeFileSync(mboxPath, mboxBytes)
        const script = [
          "import email, email.policy, mailbox, sys",
          "with open(sys.argv[1], 'rb') as f:",
          "  msg = email.message_from_bytes(f.read(), policy=email.policy.default)",
          "assert msg['Subject'] == 'Café Report €100', repr(msg['Subject'])",
          "body_plain = msg.get_body(preferencelist=('plain',)).get_content()",
          "body_html = msg.get_body(preferencelist=('html',)).get_content()",
          "assert 'Hello team!' in body_plain",
          "assert '<strong>team</strong>' in body_html",
          "atts = list(msg.iter_attachments())",
          "assert len(atts) == 1",
          "assert atts[0].get_filename() == 'data.bin'",
          "assert atts[0].get_content() == b'binary-attachment-payload-12345'",
          "mb = mailbox.mbox(sys.argv[2])",
          "msgs = list(mb)",
          "assert len(msgs) == 2, f'expected 2 mbox msgs, got {len(msgs)}'",
          "print('EMAIL_MBOX_OK')"
        ].join("\n")
        const res = ChildProcess.spawnSync("python3", ["-c", script, emlPath, mboxPath], { encoding: "utf8" })
        assert.strictEqual(res.status, 0, res.stderr || res.stdout)
        assert.isTrue(Str.includes("EMAIL_MBOX_OK")(res.stdout))
      })
    )
  }))

it.effect("validates generated multi-page PDF with Poppler pdftotext and DOCX/ODT/EPUB with Pandoc", () =>
  Effect.gen(function*() {
    const md = Markdown.decodeString(richMarkdown)
    const pdfDoc = Pdf.empty.pipe(
      Pdf.setMetadata({ title: "Poppler Check", author: "Effect Office" }),
      Pdf.append(
        Pdf.flow(
          [
            Pdf.title("Poppler Interop — €100"),
            Pdf.paragraph("Smart “quotes”, en–dash, and ellipsis…"),
            Pdf.numbered(["Step alpha", "Step beta", "Step gamma"]),
            Pdf.table(
              [
                ["Region", "Revenue"],
                ...Array.from({ length: 40 }, (_, i) => [`Region ${i + 1}`, `$${(i + 1) * 100}`])
              ],
              { header: true, headerFill: "0F172A", headerColor: "FFFFFF", stripeFill: "F8FAFC" }
            )
          ],
          { footer: (p, n) => `Page ${p} of ${n}` }
        )
      )
    )
    const pdfBytes = yield* Pdf.encode(pdfDoc)
    const docxBytes = yield* md.pipe(Convert.markdownToDocx, Docx.encode)
    const odtBytes = yield* md.pipe(Convert.markdownToOdt, Odt.encode)
    const epubBytes = yield* md.pipe(Convert.markdownToEpub, Epub.encode)

    yield* withTempDir((dir) =>
      Effect.sync(() => {
        if (hasTool("pdftotext")) {
          const pdfPath = Path.join(dir, "report.pdf")
          Fs.writeFileSync(pdfPath, pdfBytes)
          const res = ChildProcess.spawnSync("pdftotext", [pdfPath, "-"], { encoding: "utf8" })
          assert.strictEqual(res.status, 0, res.stderr)
          assert.strictEqual(Str.trim(res.stderr), "")
          assert.isTrue(Str.includes("Poppler Interop — €100")(res.stdout))
          assert.isTrue(Str.includes("Smart “quotes”, en–dash, and ellipsis…")(res.stdout))
          assert.isTrue(Str.includes("Region 40")(res.stdout))
          assert.isTrue(Str.includes("Page 2 of")(res.stdout))
        }

        if (hasTool("pandoc")) {
          const checks: ReadonlyArray<readonly [string, string, Uint8Array]> = [
            ["docx", "out.docx", docxBytes],
            ["odt", "out.odt", odtBytes],
            ["epub", "out.epub", epubBytes]
          ]
          for (const [format, filename, data] of checks) {
            const p = Path.join(dir, filename)
            Fs.writeFileSync(p, data)
            const res = ChildProcess.spawnSync("pandoc", ["-s", "-f", format, "-t", "plain", p], { encoding: "utf8" })
            assert.strictEqual(res.status, 0, `${format}: ${res.stderr}`)
            assert.isTrue(Str.includes("Quarterly Report")(res.stdout), `${format} missing heading`)
            assert.isTrue(Str.includes("North")(res.stdout), `${format} missing table content`)
            assert.isTrue(Str.includes("Item alpha")(res.stdout), `${format} missing list item`)
          }
        }
      })
    )
  }))

it.effect("verifies Mbox stream round-trip preserves multi-message bodies with mboxrd escaping", () =>
  Effect.gen(function*() {
    const body = "Intro\nFrom line 1\n>From line 2\n>>From line 3\n>>>From line 4\nEnd"
    const msg = Eml.make({ from: "a@b.test", to: "c@d.test", subject: "Quotes", text: body })
    const raw = yield* Stream.make(msg, msg).pipe(Mbox.encodeStream, Stream.runCollect)
    const decoded = yield* Stream.fromIterable(raw).pipe(Mbox.decodeStream, Stream.runCollect)
    assert.strictEqual(decoded.length, 2)
    assert.strictEqual(Str.replaceAll("\r\n", "\n")(Eml.text(decoded[0]!.email) ?? ""), body)
    assert.strictEqual(Str.replaceAll("\r\n", "\n")(Eml.text(decoded[1]!.email) ?? ""), body)
  }))

it.effect("validates Tier 2 rich outputs across Python zipfile/XML/email, Poppler pdftotext, and Pandoc", () =>
  Effect.gen(function*() {
    const tinyPng = new Uint8Array([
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
      0x04
    ])
    const docxBytes = yield* Docx.empty.pipe(
      Docx.setMetadata({ title: "Tier 2 Doc", author: "Effect Team" }),
      Docx.setPageSetup({ orientation: "landscape", margins: { top: 0.75, right: 0.75, bottom: 0.75, left: 0.75 } }),
      Docx.setFirstHeader([Docx.paragraph("First Page Only")]),
      Docx.append([
        Docx.heading(1, "Tier 2 Spec"),
        Docx.paragraph([
          "Body text with ",
          Docx.inserted("revision", { author: "Ada" }),
          Docx.footnote("Footnote body."),
          Docx.comment("Checked", "Looks great", { author: "Grace" })
        ]),
        Docx.bullets([{ content: "Level 0", items: ["Level 1"] }]),
        Docx.table([
          [Docx.cell("Span", { colSpan: 2, fill: "0F172A", color: "FFFFFF", bold: true })],
          ["Left", "Right"]
        ])
      ]),
      Docx.encode
    )
    const xlsxBytes = yield* Xlsx.empty.pipe(
      Xlsx.setMetadata({ title: "Tier 2 Sheet", author: "Finance" }),
      Xlsx.addSheet("Plan", [
        ["Metric", "Q1", "Q2"],
        ["Rev", 100, 150],
        ["Total", Xlsx.formula("SUM(B2:C2)"), null]
      ]),
      Xlsx.mergeCells("Plan", "A1:A1"),
      Xlsx.freezePanes("Plan", { rows: 1 }),
      Xlsx.setAutoFilter("Plan", "A1:C3"),
      Xlsx.setComment("Plan", "B2", "Verified", "Ops"),
      Xlsx.addDataValidation("Plan", { range: "B2:C2", type: "whole", operator: "greaterThan", min: 0 }),
      Xlsx.addConditionalFormat("Plan", { range: "B2:C2", type: "dataBar", color: "2563EB" }),
      Xlsx.setPrintSetup("Plan", { orientation: "landscape", fitToWidth: 1, fitToHeight: 0 }),
      Xlsx.encode
    )
    const pptxBytes = yield* Pptx.empty.pipe(
      Pptx.setMetadata({ title: "Tier 2 Deck", author: "Product" }),
      Pptx.append([
        Pptx.slide("Title Only", {
          title: "Architecture",
          notes: "Speaker note for slide 1",
          transition: { kind: "fade", speed: "fast" },
          shapes: [
            Pptx.textBox(
              { x: 1, y: 2, width: 4, height: 1.5, geometry: "rightArrow", fill: "2563EB", opacity: 0.85, rotation: 5 },
              ["Flow"]
            ),
            Pptx.table({ x: 1, y: 4, width: 10, height: 2 }, [
              [Pptx.cell("Header", { colSpan: 2, bold: true })],
              ["A", "B"]
            ])
          ]
        })
      ]),
      Pptx.encode
    )
    const odtBytes = yield* Odt.empty.pipe(
      Odt.setMetadata({ title: "Tier 2 ODT", author: "Effect" }),
      Odt.setHeader("ODT Header"),
      Odt.append([
        Odt.paragraph(["Link: ", Odt.link("Effect", "https://effect.website"), Odt.footnote("1", "Note")]),
        Odt.table([[Odt.cell("Merged", { colSpan: 2 })], ["1", "2"]], { header: true }),
        Odt.image(tinyPng, { width: 5 })
      ]),
      Odt.encode
    )
    const epubBytes = yield* Epub.empty.pipe(
      Epub.setMetadata({ title: "Tier 2 Book", author: "Ada", publisher: "Effect Press", subjects: ["TS"] }),
      Epub.setCover(tinyPng),
      Epub.addStylesheet("body { margin: 1em; }"),
      Epub.append([Epub.chapter("Part 1", "<h1>Part 1</h1>", "p1", [Epub.chapter("Sec 1.1", "<p>Body</p>", "s1")])]),
      Epub.encode
    )
    const basePdf = Pdf.empty.pipe(
      Pdf.append(
        Pdf.flow([
          Pdf.title("Tier 2 PDF"),
          Pdf.paragraph("Visit Effect docs", { link: "https://effect.website" }),
          Pdf.drawing(200, 60, [
            { op: "rect", x: 0, y: 0, width: 180, height: 40, fill: "2563EB", radius: 6, opacity: 0.5 },
            { op: "text", x: 10, y: 15, text: "Vector Label", size: 12, color: "FFFFFF" }
          ])
        ])
      ),
      Pdf.setOutline([{ title: "Cover", page: 0 }])
    )
    const basePdfBytes = yield* Pdf.encode(basePdf)
    const stampedPdfBytes = yield* Pdf.decode(basePdfBytes).pipe(
      Effect.map((doc) => Pdf.stamp(doc, { text: "CONFIDENTIAL STAMP", x: 72, y: 40, size: 14 })),
      Effect.flatMap(Pdf.encode)
    )
    const emlBytes = yield* Eml.make({
      from: "alice@example.com",
      to: "bob@example.com",
      subject: "Inline & RFC 2231",
      messageId: "<t2-1@example.com>",
      text: "Fallback",
      html: "<p><img src=\"cid:pic1@example.com\"/></p>",
      inline: [{ cid: "pic1@example.com", contentType: "image/png", bytes: tinyPng, filename: "pic.png" }],
      attachments: [{ filename: "café 日本語.txt", contentType: "text/plain", bytes: new TextEncoder().encode("hi") }]
    }).pipe(Eml.encode)

    yield* withTempDir((dir) =>
      Effect.sync(() => {
        if (hasTool("python3")) {
          const zips: ReadonlyArray<readonly [string, Uint8Array, string | null]> = [
            ["t2.docx", docxBytes, null],
            ["t2.xlsx", xlsxBytes, null],
            ["t2.pptx", pptxBytes, null],
            ["t2.odt", odtBytes, "application/vnd.oasis.opendocument.text"],
            ["t2.epub", epubBytes, "application/epub+zip"]
          ]
          for (const [name, data] of zips) Fs.writeFileSync(Path.join(dir, name), data)
          const emlPath = Path.join(dir, "t2.eml")
          Fs.writeFileSync(emlPath, emlBytes)
          const script = [
            "import email, email.policy, json, sys, zipfile, xml.etree.ElementTree as ET",
            "for path, expected_mime in json.loads(sys.argv[1]):",
            "  with zipfile.ZipFile(path, 'r') as zf:",
            "    assert zf.testzip() is None",
            "    if expected_mime is not None:",
            "      assert zf.infolist()[0].filename == 'mimetype'",
            "      assert zf.infolist()[0].compress_type == zipfile.ZIP_STORED",
            "    for info in zf.infolist():",
            "      if info.filename.endswith(('.xml', '.rels', '.opf', '.xhtml', '.ncx')):",
            "        ET.fromstring(zf.read(info.filename))",
            "with open(sys.argv[2], 'rb') as f:",
            "  msg = email.message_from_bytes(f.read(), policy=email.policy.default)",
            "atts = list(msg.iter_attachments())",
            "assert any(a.get_filename() == 'café 日本語.txt' for a in atts), [a.get_filename() for a in atts]",
            "print('TIER2_INTEROP_OK')"
          ].join("\n")
          const payload = JSON.stringify(zips.map(([name, , mime]) => [Path.join(dir, name), mime]))
          const res = ChildProcess.spawnSync("python3", ["-c", script, payload, emlPath], { encoding: "utf8" })
          assert.strictEqual(res.status, 0, res.stderr || res.stdout)
          assert.isTrue(Str.includes("TIER2_INTEROP_OK")(res.stdout))
        }
        if (hasTool("pdftotext")) {
          const pdfPath = Path.join(dir, "t2.pdf")
          Fs.writeFileSync(pdfPath, stampedPdfBytes)
          const res = ChildProcess.spawnSync("pdftotext", [pdfPath, "-"], { encoding: "utf8" })
          assert.strictEqual(res.status, 0, res.stderr)
          assert.strictEqual(Str.trim(res.stderr), "")
          assert.isTrue(Str.includes("Tier 2 PDF")(res.stdout))
          assert.isTrue(Str.includes("CONFIDENTIAL STAMP")(res.stdout))
        }
        if (hasTool("pandoc")) {
          const docxPath = Path.join(dir, "t2-pandoc.docx")
          Fs.writeFileSync(docxPath, docxBytes)
          const res = ChildProcess.spawnSync("pandoc", ["-s", "-f", "docx", "-t", "plain", docxPath], {
            encoding: "utf8"
          })
          assert.strictEqual(res.status, 0, res.stderr)
          assert.isTrue(Str.includes("Tier 2 Spec")(res.stdout))
          assert.isTrue(Str.includes("Footnote body.")(res.stdout))
        }
      })
    )
  }))

it.effect("smoke-tests all generated example artifacts across Detect, decoders, Poppler, Pandoc, xmllint, textutil, and Python", () =>
  Effect.gen(function*() {
    const examplesDir = Path.resolve(import.meta.dirname, "../../../examples")
    const readExample = (name: string): Uint8Array => new Uint8Array(Fs.readFileSync(Path.join(examplesDir, name)))

    // 1. Format detection and full round-trip decode across all 11 checked-in example artifacts
    const expectedFormats: ReadonlyArray<readonly [string, string]> = [
      ["why-effect.docx", "docx"],
      ["fibers.xlsx", "xlsx"],
      ["effect-ui.pptx", "pptx"],
      ["cheatsheet.pdf", "pdf"],
      ["open-doc.odt", "odt"],
      ["handbook.epub", "epub"],
      ["meetup.ics", "ics"],
      ["contact.vcf", "vcf"],
      ["invite.eml", "eml"],
      ["archive.mbox", "mbox"]
    ]
    for (const [filename, expected] of expectedFormats) {
      const detected = yield* Detect.detect(readExample(filename))
      assert.strictEqual(Option.getOrUndefined(detected)?.format, expected, `${filename}: unexpected detected format`)
    }

    const docx = yield* Docx.decode(readExample("why-effect.docx"))
    assert.strictEqual(Docx.metadata(docx).title, "Why Effect?")
    assert.isAbove(Docx.footnotes(docx).length, 0)
    assert.isAbove(Docx.comments(docx).length, 0)

    const xlsx = yield* Xlsx.decode(readExample("fibers.xlsx"))
    assert.strictEqual(Xlsx.metadata(xlsx).title, "Effect Fiber Metrics")
    assert.deepStrictEqual(Xlsx.sheetNames(xlsx), ["Fibers", "Migration"])

    const pptx = yield* Pptx.decode(readExample("effect-ui.pptx"))
    assert.strictEqual(Pptx.metadata(pptx).title, "effect/ui Overview")
    assert.include(Pptx.notes(pptx, Pptx.nodes(pptx)[0]!) ?? "", "pure component model")

    const pdf = yield* Pdf.decode(readExample("cheatsheet.pdf"))
    assert.strictEqual(Pdf.metadata(pdf).title, "Effect 4.2 Quick Reference")
    assert.strictEqual(Pdf.outline(pdf)[0]?.title, "Effect 4.2 Quick Reference")

    const odt = yield* Odt.decode(readExample("open-doc.odt"))
    assert.strictEqual(Odt.metadata(odt).title, "Effect Release Checklist")

    const epub = yield* Epub.decode(readExample("handbook.epub"))
    assert.strictEqual(Epub.metadata(epub).title, "Effect Pocket Guide")

    const ical = yield* Ical.decode(readExample("meetup.ics"))
    assert.strictEqual(Ical.todos(ical).length, 1)
    assert.strictEqual(
      Ical.expand(ical, DateTime.makeUnsafe("2026-05-01T00:00:00Z"), DateTime.makeUnsafe("2026-06-15T00:00:00Z"))
        .length,
      4
    )

    const vcard = yield* Vcard.decode(readExample("contact.vcf"))
    assert.strictEqual(Vcard.contacts(vcard)[0]?.fullName, "Ada Lovelace")

    const eml = yield* Eml.decode(readExample("invite.eml"))
    assert.strictEqual(Eml.inlineAssets(eml).length, 1)
    assert.strictEqual(Eml.attachments(eml).length, 2)

    const mbox = yield* Mbox.decode(readExample("archive.mbox")).pipe(Stream.runCollect)
    assert.strictEqual(mbox.length, 2)
    assert.strictEqual(Eml.inReplyTo(mbox[1]!.email), "<release-42@effect.website>")

    // 2. External real-world parsers & renderers
    yield* withTempDir((dir) =>
      Effect.sync(() => {
        if (hasTool("python3")) {
          const zips: ReadonlyArray<readonly [string, string | null]> = [
            [Path.join(examplesDir, "why-effect.docx"), null],
            [Path.join(examplesDir, "fibers.xlsx"), null],
            [Path.join(examplesDir, "effect-ui.pptx"), null],
            [Path.join(examplesDir, "open-doc.odt"), "application/vnd.oasis.opendocument.text"],
            [Path.join(examplesDir, "handbook.epub"), "application/epub+zip"]
          ]
          const script = [
            "import email, email.policy, json, mailbox, sys, zipfile, xml.etree.ElementTree as ET",
            "for path, expected_mime in json.loads(sys.argv[1]):",
            "  with zipfile.ZipFile(path, 'r') as zf:",
            "    assert zf.testzip() is None, f'{path}: bad crc'",
            "    if expected_mime is not None:",
            "      assert zf.infolist()[0].filename == 'mimetype'",
            "      assert zf.infolist()[0].compress_type == zipfile.ZIP_STORED",
            "      assert zf.read('mimetype').decode('utf-8') == expected_mime",
            "    for info in zf.infolist():",
            "      if info.filename.endswith(('.xml', '.rels', '.opf', '.xhtml', '.ncx')):",
            "        ET.fromstring(zf.read(info.filename))",
            "with open(sys.argv[2], 'rb') as f:",
            "  msg = email.message_from_bytes(f.read(), policy=email.policy.default)",
            "assert 'San Francisco' in msg['Subject']",
            "assert any(a.get_filename() == 'why-effect.docx' for a in msg.iter_attachments())",
            "assert any(a.get_filename() == 'meetup.ics' for a in msg.iter_attachments())",
            "mb = list(mailbox.mbox(sys.argv[3]))",
            "assert len(mb) == 2 and mb[1]['In-Reply-To'] == '<release-42@effect.website>'",
            "print('EXAMPLES_PYTHON_OK')"
          ].join("\n")
          const res = ChildProcess.spawnSync(
            "python3",
            [
              "-c",
              script,
              JSON.stringify(zips),
              Path.join(examplesDir, "invite.eml"),
              Path.join(examplesDir, "archive.mbox")
            ],
            { encoding: "utf8" }
          )
          assert.strictEqual(res.status, 0, res.stderr || res.stdout)
          assert.isTrue(Str.includes("EXAMPLES_PYTHON_OK")(res.stdout))
        }

        if (hasTool("xmllint") && hasTool("python3")) {
          // Validate all XML parts inside the refreshed DOCX/XLSX/PPTX/ODT/EPUB with libxml2 xmllint
          const extractScript = [
            "import os, sys, zipfile",
            "out_dir = sys.argv[1]",
            "for idx, path in enumerate(sys.argv[2:]):",
            "  with zipfile.ZipFile(path, 'r') as zf:",
            "    for info in zf.infolist():",
            "      if info.filename.endswith(('.xml', '.rels', '.opf', '.xhtml')):",
            "        target = os.path.join(out_dir, f'{idx}_{info.filename.replace(\"/\", \"_\")}')",
            "        with open(target, 'wb') as f: f.write(zf.read(info.filename))",
            "        print(target)"
          ].join("\n")
          const extracted = ChildProcess.spawnSync(
            "python3",
            [
              "-c",
              extractScript,
              dir,
              Path.join(examplesDir, "why-effect.docx"),
              Path.join(examplesDir, "fibers.xlsx"),
              Path.join(examplesDir, "effect-ui.pptx"),
              Path.join(examplesDir, "open-doc.odt"),
              Path.join(examplesDir, "handbook.epub")
            ],
            { encoding: "utf8" }
          )
          assert.strictEqual(extracted.status, 0, extracted.stderr)
          const xmlFiles = extracted.stdout.split("\n").filter((p) => p.length > 0)
          assert.isAbove(xmlFiles.length, 20)
          const lintRes = ChildProcess.spawnSync("xmllint", ["--noout", ...xmlFiles], { encoding: "utf8" })
          assert.strictEqual(lintRes.status, 0, lintRes.stderr)
        }

        if (hasTool("pdfinfo") && hasTool("pdftotext") && hasTool("pdftoppm")) {
          const pdfPath = Path.join(examplesDir, "cheatsheet.pdf")
          const info = ChildProcess.spawnSync("pdfinfo", [pdfPath], { encoding: "utf8" })
          assert.strictEqual(info.status, 0, info.stderr)
          assert.strictEqual(Str.trim(info.stderr), "")
          assert.isTrue(Str.includes("Effect 4.2 Quick Reference")(info.stdout))
          assert.isTrue(Str.includes("Pages:")(info.stdout))

          const text = ChildProcess.spawnSync("pdftotext", [pdfPath, "-"], { encoding: "utf8" })
          assert.strictEqual(text.status, 0, text.stderr)
          assert.strictEqual(Str.trim(text.stderr), "")
          assert.isTrue(Str.includes("effect-office 0.2")(text.stdout))
          assert.isTrue(Str.includes("Docs & API reference")(text.stdout))

          // Rasterize page 1 to PNG via Poppler pdftoppm to confirm clean rendering with zero warnings
          const outPrefix = Path.join(dir, "cheatsheet-page")
          const ppm = ChildProcess.spawnSync("pdftoppm", ["-png", "-r", "72", pdfPath, outPrefix], { encoding: "utf8" })
          assert.strictEqual(ppm.status, 0, ppm.stderr)
          const pdfWarnings = Str.trim(ppm.stderr)
            .split("\n")
            .filter((line) => line.length > 0 && !Str.startsWith("Fontconfig")(line))
          assert.deepStrictEqual(pdfWarnings, [])
          const renderedPng = Fs.readFileSync(`${outPrefix}-1.png`)
          assert.isAbove(renderedPng.length, 1000)
          assert.strictEqual(renderedPng[0], 0x89)
          assert.strictEqual(renderedPng[1], 0x50)
        }

        if (hasTool("pandoc")) {
          for (
            const [format, filename, expectedText] of [
              ["docx", "why-effect.docx", "Promise vs. Effect"],
              ["odt", "open-doc.odt", "Effect Release Checklist — 0.2.0"],
              ["epub", "handbook.epub", "Core Primitives"]
            ] as const
          ) {
            const res = ChildProcess.spawnSync(
              "pandoc",
              ["-s", "-f", format, "-t", "plain", Path.join(examplesDir, filename)],
              { encoding: "utf8" }
            )
            assert.strictEqual(res.status, 0, `${filename}: ${res.stderr}`)
            assert.isTrue(Str.includes(expectedText)(res.stdout), `${filename}: missing "${expectedText}"`)
          }
        }

        if (process.platform === "darwin" && hasTool("textutil")) {
          // Apple Cocoa native DOCX & ODT reader smoke test
          for (
            const [filename, expectedText] of [
              ["why-effect.docx", "Why Effect?"],
              ["open-doc.odt", "Effect Release Checklist"]
            ] as const
          ) {
            const res = ChildProcess.spawnSync(
              "textutil",
              ["-convert", "txt", "-stdout", Path.join(examplesDir, filename)],
              { encoding: "utf8" }
            )
            assert.strictEqual(res.status, 0, `${filename}: ${res.stderr}`)
            assert.isTrue(Str.includes(expectedText)(res.stdout), `textutil ${filename}: missing "${expectedText}"`)
          }
        }
      })
    )
  }))

it.effect("validates streamed XLSX (Python zipfile + xmllint) and V5/R6 AES-256 PDF (Poppler pdftotext -upw/-opw)", () =>
  Effect.gen(function*() {
    // 1. Streamed XLSX archive validation
    const chunks = yield* Xlsx.encodeStream(
      [
        {
          name: "Streamed",
          columns: { A: 18, B: 14 },
          freeze: { rows: 1 },
          headerStyle: { bold: true, fill: "1E293B", color: "FFFFFF" },
          rows: Stream.concat(
            Stream.make(["Item & Label", "Value", "Date", "Double"] as const),
            Stream.range(1, 1_000).pipe(
              Stream.map((n) =>
                [`Row <${n}>`, n, DateTime.makeUnsafe("2026-07-01T00:00:00Z"), Xlsx.formula(`B${n + 1}*2`)] as const
              )
            )
          )
        }
      ],
      { metadata: { title: "Stream Interop" } }
    ).pipe(Stream.runCollect)
    const totalLen = chunks.reduce((n, c) => n + c.length, 0)
    const streamedXlsx = new Uint8Array(totalLen)
    let off = 0
    for (const c of chunks) {
      streamedXlsx.set(c, off)
      off += c.length
    }

    // 2. V5 / R=6 AES-256 encrypted PDF validated by both Poppler and Pdf.decode
    const enc = new TextEncoder()
    const zeroIv = new Uint8Array(16)
    const bytesToLatin1 = (b: Uint8Array) => Arr.join(Arr.map(Arr.fromIterable(b), (c) => String.fromCharCode(c)), "")
    const concat = (...parts: ReadonlyArray<Uint8Array>): Uint8Array => {
      const len = parts.reduce((n, p) => n + p.length, 0)
      const out = new Uint8Array(len)
      let p = 0
      for (const part of parts) {
        out.set(part, p)
        p += part.length
      }
      return out
    }
    const fileKey = Uint8Array.from({ length: 32 }, (_, i) => (i * 7 + 3) & 0xff)
    const uValSalt = new Uint8Array([11, 12, 13, 14, 15, 16, 17, 18])
    const uKeySalt = new Uint8Array([21, 22, 23, 24, 25, 26, 27, 28])
    const oValSalt = new Uint8Array([31, 32, 33, 34, 35, 36, 37, 38])
    const oKeySalt = new Uint8Array([41, 42, 43, 44, 45, 46, 47, 48])
    const uPw = enc.encode("poppler-user")
    const oPw = enc.encode("poppler-owner")
    const uValHash = yield* computeR6Hash(uPw, uValSalt)
    const uEntry = concat(uValHash, uValSalt, uKeySalt)
    const uKek = yield* computeR6Hash(uPw, uKeySalt)
    const ueEntry = yield* aesCbcEncryptNoPad(uKek, zeroIv, fileKey)
    const oValHash = yield* computeR6Hash(oPw, oValSalt, uEntry)
    const oEntry = concat(oValHash, oValSalt, oKeySalt)
    const oKek = yield* computeR6Hash(oPw, oKeySalt, uEntry)
    const oeEntry = yield* aesCbcEncryptNoPad(oKek, zeroIv, fileKey)
    const permsVal = -4
    const permsPlain = new Uint8Array(16)
    new DataView(permsPlain.buffer).setInt32(0, permsVal, true)
    permsPlain.set([0xff, 0xff, 0xff, 0xff, 0x54, 0x61, 0x64, 0x62, 1, 2, 3, 4], 4)
    const permsEntry = yield* aesCbcEncryptNoPad(fileKey, zeroIv, permsPlain)
    const iv = new Uint8Array(16).fill(0x2b)
    const plain = enc.encode("BT /F1 12 Tf 72 720 Td (Poppler AES256 Verified) Tj ET")
    const encStream = yield* Effect.promise(() =>
      crypto.subtle
        .importKey("raw", fileKey as Uint8Array<ArrayBuffer>, "AES-CBC", false, ["encrypt"])
        .then((ck) =>
          crypto.subtle.encrypt(
            { name: "AES-CBC", iv: iv as Uint8Array<ArrayBuffer> },
            ck,
            plain as Uint8Array<ArrayBuffer>
          )
        )
        .then((ct) => concat(iv, new Uint8Array(ct)))
    )
    const objs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)]])]])],
          ["Contents", pdfRef(5)]
        ])
      ],
      [4, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
      [5, pdfStream([], encStream)],
      [
        6,
        pdfDict([
          ["Filter", pdfName("Standard")],
          ["V", 5],
          ["R", 6],
          ["Length", 256],
          [
            "CF",
            pdfDict([
              ["StdCF", pdfDict([["CFM", pdfName("AESV3")], ["AuthEvent", pdfName("DocOpen")], ["Length", 32]])]
            ])
          ],
          ["StmF", pdfName("StdCF")],
          ["StrF", pdfName("StdCF")],
          ["P", permsVal],
          ["O", pdfString(bytesToLatin1(oEntry))],
          ["U", pdfString(bytesToLatin1(uEntry))],
          ["OE", pdfString(bytesToLatin1(oeEntry))],
          ["UE", pdfString(bytesToLatin1(ueEntry))],
          ["Perms", pdfString(bytesToLatin1(permsEntry))]
        ])
      ]
    ])
    const rawBytes = writePdf(objs, 1)
    let rawStr = ""
    for (let i = 0; i < rawBytes.length; i++) rawStr += String.fromCharCode(rawBytes[i]!)
    const patched = Str.replace("/Root 1 0 R", "/Root 1 0 R /Encrypt 6 0 R")(rawStr)
    const r6PdfBytes = new Uint8Array(patched.length)
    for (let i = 0; i < patched.length; i++) r6PdfBytes[i] = Option.getOrElse(Str.charCodeAt(i)(patched), () => 0)

    // Confirm effect-office itself decodes the exact same bytes
    const decodedPdf = yield* Pdf.decode(r6PdfBytes, { password: "poppler-user" })
    const decodedPdfText = yield* Pdf.text(decodedPdf)
    assert.strictEqual(Str.trim(decodedPdfText), "Poppler AES256 Verified")

    // 3. Streamed ODS archive validation (uncompressed mimetype first + strict XML)
    const odsChunks = yield* Ods.encodeStream(
      [
        {
          name: "StreamedOds",
          columnWidths: [4.5, 3.0],
          headerStyle: { bold: true, fill: "1E293B", color: "FFFFFF" },
          rows: Stream.concat(
            Stream.make(["Item & Label", "Value"] as const),
            Stream.range(1, 500).pipe(Stream.map((n) => [`Row <${n}>`, n] as const))
          )
        }
      ],
      { metadata: { title: "Stream ODS Interop" } }
    ).pipe(Stream.runCollect)
    const odsTotal = odsChunks.reduce((n, c) => n + c.length, 0)
    const streamedOds = new Uint8Array(odsTotal)
    let odsOff = 0
    for (const c of odsChunks) {
      streamedOds.set(c, odsOff)
      odsOff += c.length
    }

    yield* withTempDir((dir) =>
      Effect.sync(() => {
        const xlsxPath = Path.join(dir, "streamed.xlsx")
        const odsPath = Path.join(dir, "streamed.ods")
        Fs.writeFileSync(xlsxPath, streamedXlsx)
        Fs.writeFileSync(odsPath, streamedOds)
        if (hasTool("python3")) {
          const script = [
            "import sys, zipfile, xml.etree.ElementTree as ET",
            "with zipfile.ZipFile(sys.argv[1], 'r') as zf:",
            "  assert zf.testzip() is None",
            "  infos = zf.infolist()",
            "  assert infos[0].filename == '[Content_Types].xml'",
            "  for info in infos:",
            "    if info.filename.endswith(('.xml', '.rels')):",
            "      ET.fromstring(zf.read(info.filename))",
            "with zipfile.ZipFile(sys.argv[2], 'r') as zf:",
            "  assert zf.testzip() is None",
            "  infos = zf.infolist()",
            "  assert infos[0].filename == 'mimetype'",
            "  assert infos[0].compress_type == zipfile.ZIP_STORED",
            "  assert zf.read('mimetype').decode('utf-8') == 'application/vnd.oasis.opendocument.spreadsheet'",
            "  for info in infos:",
            "    if info.filename.endswith('.xml'):",
            "      ET.fromstring(zf.read(info.filename))",
            "print('STREAM_ZIP_OK')"
          ].join("\n")
          const res = ChildProcess.spawnSync("python3", ["-c", script, xlsxPath, odsPath], { encoding: "utf8" })
          assert.strictEqual(res.status, 0, res.stderr || res.stdout)
          assert.isTrue(Str.includes("STREAM_ZIP_OK")(res.stdout))
        }
        if (hasTool("pdftotext")) {
          const pdfPath = Path.join(dir, "aes256-r6.pdf")
          Fs.writeFileSync(pdfPath, r6PdfBytes)
          const resUser = ChildProcess.spawnSync("pdftotext", ["-upw", "poppler-user", pdfPath, "-"], {
            encoding: "utf8"
          })
          assert.strictEqual(resUser.status, 0, resUser.stderr)
          assert.isTrue(Str.includes("Poppler AES256 Verified")(resUser.stdout))
          const resOwner = ChildProcess.spawnSync("pdftotext", ["-opw", "poppler-owner", pdfPath, "-"], {
            encoding: "utf8"
          })
          assert.strictEqual(resOwner.status, 0, resOwner.stderr)
          assert.isTrue(Str.includes("Poppler AES256 Verified")(resOwner.stdout))
        }
      })
    )
  }))
