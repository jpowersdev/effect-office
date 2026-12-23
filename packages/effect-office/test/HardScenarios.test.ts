import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Cause from "effect/Cause"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Exit from "effect/Exit"
import * as Option from "effect/Option"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Detect from "../src/Detect.ts"
import * as Docx from "../src/Docx.ts"
import * as Eml from "../src/Eml.ts"
import * as Epub from "../src/Epub.ts"
import * as Ical from "../src/Ical.ts"
import { fold, unfold } from "../src/internal/contentLines.ts"
import { writeZipFiles } from "../src/internal/zip.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Mbox from "../src/Mbox.ts"
import * as Mime from "../src/Mime.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Vcard from "../src/Vcard.ts"
import * as Xlsx from "../src/Xlsx.ts"
import { fixture } from "./utils.ts"

const utf8 = (s: string) => new TextEncoder().encode(s)
const isOfficeError = Schema.is(OfficeError)

const chunkBytes = (bytes: Uint8Array, size: number): ReadonlyArray<Uint8Array> => {
  const chunks: Array<Uint8Array> = []
  for (let i = 0; i < bytes.length; i += size) {
    chunks.push(bytes.subarray(i, Math.min(bytes.length, i + size)))
  }
  return chunks
}

it.layer(NodeServices.layer)("Hard scenarios", (it) => {
  it.effect("PDF incremental update (/Prev), nested /Pages MediaBox inheritance + Rotate, and malformed-EOL foreign PDFs", () =>
    Effect.gen(function*() {
      // Build a real 2-revision incremental-update PDF with nested /Pages tree and /Rotate 90
      const rev1Header = "%PDF-1.4\n"
      const obj1 = "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n"
      const obj2 = "2 0 obj\n<< /Type /Pages /Kids [5 0 R] /Count 1 >>\nendobj\n"
      const obj5 = "5 0 obj\n<< /Type /Pages /Parent 2 0 R /MediaBox [0 0 500 700] /Kids [3 0 R] /Count 1 >>\nendobj\n"
      const obj3 =
        "3 0 obj\n<< /Type /Page /Parent 5 0 R /Rotate 90 /Resources << /Font << /F1 6 0 R >> >> /Contents 4 0 R >>\nendobj\n"
      const s1 = "BT /F1 12 Tf 72 600 Td (Old Revision) Tj ET"
      const obj4v1 = `4 0 obj\n<< /Length ${s1.length} >>\nstream\n${s1}\nendstream\nendobj\n`
      const obj6 = "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n"

      const off1 = rev1Header.length
      const off2 = off1 + obj1.length
      const off5 = off2 + obj2.length
      const off3 = off5 + obj5.length
      const off4v1 = off3 + obj3.length
      const off6 = off4v1 + obj4v1.length
      const xref1Off = off6 + obj6.length
      const pad10 = (n: number) => Str.padStart(10, "0")(String(n))
      const xref1 = [
        "xref",
        "0 7",
        "0000000000 65535 f ",
        `${pad10(off1)} 00000 n `,
        `${pad10(off2)} 00000 n `,
        `${pad10(off3)} 00000 n `,
        `${pad10(off4v1)} 00000 n `,
        `${pad10(off5)} 00000 n `,
        `${pad10(off6)} 00000 n `,
        `trailer\n<< /Size 7 /Root 1 0 R >>\nstartxref\n${xref1Off}\n%%EOF\n`
      ].join("\n")

      const rev1 = rev1Header + obj1 + obj2 + obj5 + obj3 + obj4v1 + obj6 + xref1

      // Revision 2 overrides object 4 only and points /Prev to xref1Off
      const s2 = "BT /F1 12 Tf 72 600 Td (Updated Revision Two) Tj ET"
      const obj4v2 = `4 0 obj\n<< /Length ${s2.length} >>\nstream\n${s2}\nendstream\nendobj\n`
      const off4v2 = rev1.length
      const xref2Off = off4v2 + obj4v2.length
      const xref2 = [
        "xref",
        "4 1",
        `${pad10(off4v2)} 00000 n `,
        `trailer\n<< /Size 7 /Root 1 0 R /Prev ${xref1Off} >>\nstartxref\n${xref2Off}\n%%EOF\n`
      ].join("\n")

      const fullIncremental = utf8(rev1 + obj4v2 + xref2)
      const decoded = yield* Pdf.decode(fullIncremental)
      const pages = Pdf.pages(decoded)
      assert.strictEqual(pages.length, 1)
      assert.strictEqual(pages[0]!.width, 700)
      assert.strictEqual(pages[0]!.height, 500)
      assert.strictEqual(pages[0]!.rotation, 90)
      const text = yield* Pdf.text(decoded)
      assert.isTrue(Str.includes("Updated Revision Two")(text))
      assert.isFalse(Str.includes("Old Revision")(text))

      // Tricky pdf-lib foreign PDFs: trailing space before stream CRLF & missing endobj keyword
      const eolBytes = yield* fixture("foreign/pdflib-invalid-stream-eol.pdf")
      const eolDoc = yield* Pdf.decode(eolBytes)
      assert.strictEqual(Pdf.pages(eolDoc).length, 2)
      const eolText = yield* Pdf.text(eolDoc)
      assert.isTrue(Str.includes("7402956928")(eolText))

      const missingEndobjBytes = yield* fixture("foreign/pdflib-missing-endobj.pdf")
      const missingEndobjDoc = yield* Pdf.decode(missingEndobjBytes)
      assert.strictEqual(Pdf.pages(missingEndobjDoc).length, 1)
      const missingText = yield* Pdf.text(missingEndobjDoc)
      assert.isTrue(Str.includes("Financements")(missingText))
    }))

  it.effect("Docx 3-run split replaceText across header/footer/table and Markdown<->Docx conversion idempotence", () =>
    Effect.gen(function*() {
      const doc = Docx.empty.pipe(
        Docx.setHeader([Docx.paragraph([Docx.text("{{na", { bold: true }), Docx.text("me", { italic: true }), "}}"])]),
        Docx.setFooter([Docx.paragraph(["Footer: ", Docx.text("{{", { bold: true }), "name}}"])]),
        Docx.append([
          Docx.paragraph([
            Docx.text("Hi {{na", { bold: true }),
            Docx.text("me", { italic: true }),
            Docx.text("}}!", { underline: true })
          ]),
          Docx.table([[["{{", Docx.text("name", { bold: true }), "}}"]]])
        ]),
        Docx.replaceText("{{name}}", "Ada")
      )
      const bytes = yield* Docx.encode(doc)
      const back = yield* Docx.decode(bytes)
      assert.strictEqual(Docx.header(back), "Ada")
      assert.strictEqual(Docx.footer(back), "Footer: Ada")
      assert.deepStrictEqual(back.pipe(Docx.nodes, Arr.map((n) => n.text)), ["Hi Ada!", "Ada"])

      // Fixed-point idempotence: md -> docx -> md1 -> docx -> md2 => md1 === md2
      const sourceMd = Markdown.decodeString([
        "# Report Title",
        "",
        "## Overview",
        "",
        "Intro with **bold**, *italic*, `inline()`, and [Effect](https://effect.website).",
        "",
        "> Important callout.",
        "",
        "- Alpha",
        "- Beta",
        "",
        "```ts",
        "const answer = 42",
        "```",
        "",
        "| Key | Value |",
        "| --- | --- |",
        "| A | 1 |",
        "| B | 2 |",
        ""
      ].join("\n"))
      const md1 = sourceMd.pipe(Convert.markdownToDocx, Convert.docxToMarkdown, Markdown.encodeString)
      const md2 = Markdown.decodeString(md1).pipe(Convert.markdownToDocx, Convert.docxToMarkdown, Markdown.encodeString)
      assert.strictEqual(md2, md1)
    }))

  it.effect("Xlsx extreme columns/sparse rows/multiline CSV and ODS huge trailing repeat counts", () =>
    Effect.gen(function*() {
      const wb = Xlsx.empty.pipe(
        Xlsx.addSheet("Stress", [["h1", "h2"]]),
        Xlsx.setCells("Stress", {
          AA1: "col27",
          AZ1: "col52",
          XFD1: "maxCol",
          A500: "sparse500",
          A2: "hello, \"world\" & <xml>\nline2"
        })
      )
      const wbBytes = yield* Xlsx.encode(wb)
      const wbBack = yield* Xlsx.decode(wbBytes)
      assert.strictEqual(wbBack.pipe(Xlsx.cell("Stress", "XFD1"), Option.getOrUndefined)?.value, "maxCol")
      assert.strictEqual(wbBack.pipe(Xlsx.cell("Stress", "A500"), Option.getOrUndefined)?.value, "sparse500")
      assert.strictEqual(
        wbBack.pipe(Xlsx.cell("Stress", "A2"), Option.getOrUndefined)?.value,
        "hello, \"world\" & <xml>\nline2"
      )

      const csvSheet = Xlsx.empty.pipe(
        Xlsx.addSheet("Csv", [["h1", "h2"], ["hello, \"world\" & <xml>\nline2", 42]])
      )
      const csv = yield* Xlsx.toCsv(csvSheet, "Csv")
      const wbFromCsv = yield* Xlsx.addSheetFromCsv(Xlsx.empty, "Round", csv)
      assert.strictEqual(Xlsx.rows(wbFromCsv, "Round")[1]![0], "hello, \"world\" & <xml>\nline2")

      // Synthetic ODS with LibreOffice-style huge trailing repeats (1024 cols & 1048576 empty rows) + real data repeats
      const contentXml = [
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
        "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
        "<office:body><office:spreadsheet>",
        "<table:table table:name=\"Repeated\">",
        "<table:table-row table:number-rows-repeated=\"2\">",
        "<table:table-cell office:value-type=\"string\" table:number-columns-repeated=\"3\"><text:p>dup</text:p></table:table-cell>",
        "<table:table-cell table:number-columns-repeated=\"1024\"/>",
        "</table:table-row>",
        "<table:table-row table:number-rows-repeated=\"1048576\">",
        "<table:table-cell table:number-columns-repeated=\"1024\"/>",
        "</table:table-row>",
        "</table:table>",
        "</office:spreadsheet></office:body></office:document-content>"
      ].join("")
      const odsBytes = yield* writeZipFiles([
        Zip.file("mimetype", utf8("application/vnd.oasis.opendocument.spreadsheet"), { method: "Store" }),
        Zip.file("content.xml", utf8(contentXml))
      ])
      const ods = yield* Ods.decode(odsBytes)
      assert.deepStrictEqual(Ods.rows(ods, "Repeated"), [
        ["dup", "dup", "dup"],
        ["dup", "dup", "dup"]
      ])
    }))

  it("Markdown GFM escaped pipes, inline code pipes, code-fenced syntax, and unclosed markers", () => {
    const md = [
      "| Param | Type |",
      "| --- | --- |",
      "| union | `string | number` |",
      "| literal | a \\| b |",
      "",
      "```md",
      "# Not a heading",
      "---",
      "| not | a | table |",
      "```",
      "",
      "Unclosed *star **bold `code [link(url"
    ].join("\n")
    const doc = Markdown.decodeString(md)
    assert.deepStrictEqual(Arr.map(doc.blocks, (b) => b._tag), ["Table", "CodeBlock", "Paragraph"])
    const table = doc.blocks[0]!
    assert.strictEqual(table._tag, "Table")
    if (table._tag === "Table") {
      assert.strictEqual(table.rows.length, 2)
      assert.strictEqual(Markdown.plainText(table.rows[0]![1]!), "string | number")
      assert.strictEqual(Markdown.plainText(table.rows[1]![1]!), "a | b")
    }
    // Canonical serialize + re-parse keeps exact 2-column table
    const round = doc.pipe(Markdown.encodeString, Markdown.decodeString)
    assert.strictEqual(round.blocks[0]!._tag, "Table")
    if (round.blocks[0]!._tag === "Table") {
      assert.strictEqual(Markdown.plainText(round.blocks[0]!.rows[0]![1]!), "string | number")
      assert.strictEqual(Markdown.plainText(round.blocks[0]!.rows[1]![1]!), "a | b")
    }
  })

  it.effect("3-level nested MIME, mixed RFC 2047 B+Q headers, and Mbox prime chunk boundaries", () =>
    Effect.gen(function*() {
      const nestedMime = [
        "From: sender@example.com",
        "To: recv@example.com",
        "Received: hop1",
        "Received: hop2",
        "Subject: =?UTF-8?B?VGVzdA==?= =?UTF-8?Q?_Nested_Caf=C3=A9?=",
        "MIME-Version: 1.0",
        "Content-Type: multipart/mixed; boundary=\"mix\"",
        "",
        "--mix",
        "Content-Type: multipart/related; boundary=\"rel\"",
        "",
        "--rel",
        "Content-Type: multipart/alternative; boundary=\"alt\"",
        "",
        "--alt",
        "Content-Type: text/plain; charset=utf-8",
        "",
        "Plain body",
        "--alt",
        "Content-Type: text/html; charset=utf-8",
        "",
        "<p>HTML body</p>",
        "--alt--",
        "--rel",
        "Content-Type: image/png; name=\"dot.png\"",
        "Content-Disposition: inline; filename=\"dot.png\"",
        "Content-Transfer-Encoding: base64",
        "",
        "iVBORw0KGgo=",
        "--rel--",
        "--mix",
        "Content-Type: application/pdf; name=\"doc.pdf\"",
        "Content-Disposition: attachment; filename=\"doc.pdf\"",
        "Content-Transfer-Encoding: base64",
        "",
        "JVBERi0xLjQK",
        "--mix--"
      ].join("\r\n")

      const eml = yield* Eml.decodeString(nestedMime)
      assert.strictEqual(Eml.subject(eml), "Test Nested Café")
      assert.strictEqual(Eml.text(eml), "Plain body")
      assert.strictEqual(Eml.html(eml), "<p>HTML body</p>")
      assert.strictEqual(Eml.attachments(eml).length, 2)

      const mboxBytes = yield* Mbox.encode([eml, eml])
      for (const size of [1, 3, 7, 13]) {
        const viaStream = yield* Stream.fromIterable(chunkBytes(mboxBytes, size)).pipe(
          Mbox.decodeStream,
          Stream.runCollect
        )
        const viaChannel = yield* Stream.fromIterable(chunkBytes(mboxBytes, size)).pipe(
          Stream.pipeThroughChannel(Mbox.decodeChannel()),
          Stream.runCollect
        )
        assert.strictEqual(viaStream.length, 2)
        assert.strictEqual(viaChannel.length, 2)
        assert.strictEqual(Eml.subject(viaStream[0]!.email), "Test Nested Café")
      }
    }))

  it.effect("Multi-component ICS preservation, UTF-8 75-octet boundary folding, and grouped vCard properties", () =>
    Effect.gen(function*() {
      // Exact 75-octet fold/unfold round-trip across every byte alignment 70..78 with 4-byte emoji & 3-byte CJK
      for (let prefixLen = 70; prefixLen <= 78; prefixLen++) {
        const line = `SUMMARY:${Str.repeat(prefixLen)("a")}🚀日本語end`
        const folded = fold(line)
        for (const piece of Str.split("\r\n")(folded)) {
          assert.isTrue(utf8(piece).length <= 75)
        }
        assert.deepStrictEqual(unfold(folded), [line])
      }

      const multiIcs = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "BEGIN:VTIMEZONE",
        "TZID:UTC",
        "END:VTIMEZONE",
        "BEGIN:VTODO",
        "UID:todo-1",
        "SUMMARY:Keep Todo",
        "END:VTODO",
        "BEGIN:VJOURNAL",
        "UID:journal-1",
        "SUMMARY:Keep Journal",
        "END:VJOURNAL",
        "BEGIN:VEVENT",
        "UID:ev-1",
        "DTSTART:20260501T100000Z",
        "SUMMARY:Keep Me",
        "BEGIN:VALARM",
        "ACTION:DISPLAY",
        "TRIGGER:-PT15M",
        "END:VALARM",
        "END:VEVENT",
        "BEGIN:VEVENT",
        "UID:ev-2",
        "DTSTART:20260502T100000Z",
        "SUMMARY:Replace Me",
        "END:VEVENT",
        "END:VCALENDAR"
      ].join("\r\n")
      const cal = yield* Ical.decodeString(multiIcs)
      const edited = Ical.flatMap(cal, (ev) =>
        ev.uid === "ev-2"
          ? [Ical.event({ uid: "ev-2", summary: "Replaced", start: DateTime.makeUnsafe("2026-05-03T10:00:00Z") })]
          : [ev])
      const out = Ical.encodeString(edited)
      assert.isTrue(Str.includes("BEGIN:VTIMEZONE")(out))
      assert.isTrue(Str.includes("BEGIN:VTODO")(out))
      assert.isTrue(Str.includes("BEGIN:VJOURNAL")(out))
      assert.isTrue(Str.includes("BEGIN:VALARM")(out))
      assert.isTrue(Str.includes("SUMMARY:Keep Me")(out))
      assert.isTrue(Str.includes("SUMMARY:Replaced")(out))

      const groupedVcf = [
        "BEGIN:VCARD",
        "VERSION:3.0",
        "FN:Ada",
        "item1.EMAIL;TYPE=INTERNET:ada@work.test",
        "item1.X-ABLabel:_$!<Work>!$_",
        "END:VCARD",
        "BEGIN:VCARD",
        "VERSION:4.0",
        "FN:Grace",
        "END:VCARD"
      ].join("\r\n")
      const book = yield* Vcard.decodeString(groupedVcf)
      const kept = Vcard.flatMap(book, (c) => [c])
      const outVcf = Vcard.encodeString(kept)
      assert.isTrue(Str.includes("item1.EMAIL")(outVcf))
      assert.isTrue(Str.includes("item1.X-ABLABEL")(outVcf))
    }))

  it.effect("Truncated and garbage inputs fail with typed OfficeError (never untyped defects) across all decoders", () =>
    Effect.gen(function*() {
      const samples: ReadonlyArray<
        readonly [string, Uint8Array, (bytes: Uint8Array) => Effect.Effect<unknown, OfficeError>]
      > = [
        ["docx", yield* fixture("foreign.docx"), Docx.decode],
        ["xlsx", yield* fixture("foreign.xlsx"), Xlsx.decode],
        ["pptx", yield* fixture("foreign.pptx"), Pptx.decode],
        ["pdf", yield* fixture("foreign/ffc.pdf"), Pdf.decode],
        ["epub", yield* fixture("foreign/pandoc-sample.epub"), Epub.decode],
        ["odt", yield* fixture("foreign/pandoc-sample.odt"), Odt.decode],
        ["ods", yield* fixture("foreign/ffc.ods"), Ods.decode],
        ["odp", yield* fixture("foreign/tika-master-footer.odp"), Odp.decode]
      ]

      const noise = Bytes.concat([utf8("not-a-valid-file"), new Uint8Array([0, 1, 2, 255, 254, 128])])

      for (const [label, full, decode] of samples) {
        for (const frac of [0, 0.05, 0.25, 0.5]) {
          const cut = full.subarray(0, Math.floor(full.length * frac))
          const exit = yield* Effect.exit(decode(cut))
          assert.isTrue(Exit.isFailure(exit), `${label} at ${frac} should fail`)
          if (Exit.isFailure(exit)) {
            const err = Cause.findErrorOption(exit.cause)
            assert.isTrue(Option.isSome(err) && isOfficeError(err.value), `${label} at ${frac} threw defect`)
          }
        }
        const noiseExit = yield* Effect.exit(decode(noise))
        assert.isTrue(Exit.isFailure(noiseExit), `${label} noise should fail`)
        if (Exit.isFailure(noiseExit)) {
          const err = Cause.findErrorOption(noiseExit.cause)
          assert.isTrue(Option.isSome(err) && isOfficeError(err.value), `${label} noise threw defect`)
        }
      }

      // Text decoders reject garbage with typed OfficeError
      const textDecoders: ReadonlyArray<(bytes: Uint8Array) => Effect.Effect<unknown, OfficeError>> = [
        Ical.decode,
        Vcard.decode,
        Mime.decode,
        Eml.decode
      ]
      for (const decode of textDecoders) {
        const exit = yield* Effect.exit(decode(noise))
        assert.isTrue(Exit.isFailure(exit))
        if (Exit.isFailure(exit)) {
          const err = Cause.findErrorOption(exit.cause)
          assert.isTrue(Option.isSome(err) && isOfficeError(err.value))
        }
      }

      const detectedNoise = yield* Detect.detect(noise)
      assert.strictEqual(Option.getOrUndefined(detectedNoise), undefined)
    }))
})
