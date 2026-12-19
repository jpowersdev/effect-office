import { assert, it } from "@effect/vitest"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as ChildProcess from "node:child_process"
import * as Fs from "node:fs"
import * as Os from "node:os"
import * as Path from "node:path"
import * as Convert from "../src/Convert.ts"
import * as Docx from "../src/Docx.ts"
import * as Eml from "../src/Eml.ts"
import * as Epub from "../src/Epub.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Mbox from "../src/Mbox.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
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
