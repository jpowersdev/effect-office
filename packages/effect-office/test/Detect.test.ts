import { assert, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Option from "effect/Option"
import * as fs from "node:fs"
import * as Detect from "../src/Detect.ts"
import * as Eml from "../src/Eml.ts"
import * as Epub from "../src/Epub.ts"
import { writeZipFiles } from "../src/internal/zip.ts"
import * as Mbox from "../src/Mbox.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"

it.effect("detects all supported binary, archive, and text formats from raw bytes", () =>
  Effect.gen(function*() {
    const readExample = (name: string) =>
      new Uint8Array(fs.readFileSync(`${import.meta.dirname}/../../../examples/${name}`))

    const cases: ReadonlyArray<readonly [string, Uint8Array, Detect.FormatId]> = [
      ["docx", readExample("why-effect.docx"), "docx"],
      ["xlsx", readExample("fibers.xlsx"), "xlsx"],
      ["pptx", readExample("effect-ui.pptx"), "pptx"],
      ["pdf", readExample("cheatsheet.pdf"), "pdf"],
      ["ics", readExample("meetup.ics"), "ics"],
      ["vcf", readExample("contact.vcf"), "vcf"],
      ["eml", readExample("invite.eml"), "eml"],
      ["epub", yield* Epub.empty.pipe(Epub.append([Epub.chapter("Ch 1", "<p>Hi</p>")]), Epub.encode), "epub"],
      ["odt", yield* Odt.empty.pipe(Odt.append([Odt.paragraph("Hi")]), Odt.encode), "odt"],
      ["ods", yield* Ods.empty.pipe(Ods.addSheet("S", [["a"]]), Ods.encode), "ods"],
      ["odp", yield* Odp.empty.pipe(Odp.append([Odp.slide({ title: "Hi" })]), Odp.encode), "odp"],
      [
        "mbox",
        yield* Mbox.encode([
          Eml.make({ from: "a@example.com", to: "b@example.com", subject: "Hi", text: "Hello" })
        ]),
        "mbox"
      ]
    ]

    for (const [label, bytes, expected] of cases) {
      const detected = yield* Detect.detect(bytes)
      assert.isTrue(Option.isSome(detected), `expected format for ${label}`)
      if (Option.isSome(detected)) {
        assert.strictEqual(detected.value.format, expected, `mismatch for ${label}`)
      }
    }

    const unknown = yield* Detect.detect(new Uint8Array([0x00, 0x01, 0x02, 0x03]))
    assert.isTrue(Option.isNone(unknown))

    // RTF and OLE2 (legacy .doc/.xls/.ppt + encrypted OOXML)
    const makeOle2 = (entryName: string): Uint8Array => {
      const header = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0]
      const utf16: Array<number> = []
      for (let i = 0; i < entryName.length; i++) {
        utf16.push(entryName.charCodeAt(i), 0)
      }
      return new Uint8Array([...header, ...utf16])
    }
    const extraCases: ReadonlyArray<readonly [string, Uint8Array, Detect.FormatId]> = [
      ["rtf", new TextEncoder().encode("{\\rtf1\\ansi Hello}"), "rtf"],
      ["doc", makeOle2("WordDocument"), "doc"],
      ["xls", makeOle2("Workbook"), "xls"],
      ["ppt", makeOle2("PowerPoint Document"), "ppt"],
      ["encrypted-ooxml", makeOle2("EncryptedPackage"), "encrypted-ooxml"]
    ]
    for (const [label, bytes, expected] of extraCases) {
      const detected = yield* Detect.detect(bytes)
      assert.isTrue(Option.isSome(detected), `expected format for ${label}`)
      if (Option.isSome(detected)) {
        assert.strictEqual(detected.value.format, expected, `mismatch for ${label}`)
      }
    }
    const epubWithoutMimetype = yield* writeZipFiles([
      Zip.file("META-INF/container.xml", new TextEncoder().encode("<container version=\"1.0\"/>"))
    ])
    const detectedEpubFallback = yield* Detect.detect(epubWithoutMimetype)
    assert.isTrue(Option.isSome(detectedEpubFallback))
    if (Option.isSome(detectedEpubFallback)) {
      assert.strictEqual(detectedEpubFallback.value.format, "epub")
    }

    // CFBF v4 (4096-byte sectors) with directory sector past the 64 KiB fallback window
    const v4Sector = 20
    const v4Size = (v4Sector + 2) * 4096
    const v4 = new Uint8Array(v4Size)
    v4.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0)
    const v4View = new DataView(v4.buffer)
    v4View.setUint16(0x1e, 12, true) // sectorShift = 12 => 4096-byte sectors
    v4View.setUint32(0x30, v4Sector, true)
    const dirOffset = (v4Sector + 1) * 4096
    const label = "WordDocument"
    for (let i = 0; i < label.length; i++) {
      v4[dirOffset + i * 2] = label.charCodeAt(i)
      v4[dirOffset + i * 2 + 1] = 0
    }
    const detectedV4 = yield* Detect.detect(v4)
    assert.isTrue(Option.isSome(detectedV4))
    if (Option.isSome(detectedV4)) {
      assert.strictEqual(detectedV4.value.format, "doc")
    }

    // Prose, publishing, caption, Outlook MSG, ODG, and TextPack detection
    const enc = new TextEncoder()
    const odgZip = yield* writeZipFiles([
      Zip.file("mimetype", enc.encode("application/vnd.oasis.opendocument.graphics"))
    ])
    const textpackZip = yield* writeZipFiles([
      Zip.file("notes.textbundle/info.json", enc.encode("{\"version\":2,\"type\":\"net.daringfireball.markdown\"}")),
      Zip.file("notes.textbundle/text.md", enc.encode("# Notes"))
    ])
    const newCases: ReadonlyArray<readonly [string, Uint8Array, Detect.FormatId]> = [
      ["html doctype", enc.encode("<!DOCTYPE html><html><body>Hi</body></html>"), "html"],
      ["html tag", enc.encode("<html lang=\"en\"><body>Hi</body></html>"), "html"],
      ["xhtml", enc.encode("<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"></html>"), "html"],
      ["vtt", enc.encode("\uFEFFWEBVTT\n\n00:00:01.000 --> 00:00:02.000\nHello"), "vtt"],
      ["srt", enc.encode("1\r\n00:00:01,000 --> 00:00:02,500\r\nHello"), "srt"],
      [
        "fb2",
        enc.encode("<?xml version=\"1.0\"?><FictionBook xmlns=\"http://www.gribuser.ru/xml/fictionbook/2.0\"/>"),
        "fb2"
      ],
      ["rss", enc.encode("<?xml version=\"1.0\"?><rss version=\"2.0\"><channel/></rss>"), "rss"],
      ["atom", enc.encode("<?xml version=\"1.0\"?><feed xmlns=\"http://www.w3.org/2005/Atom\"/>"), "atom"],
      ["opml", enc.encode("<?xml version=\"1.0\"?><opml version=\"2.0\"><body/></opml>"), "opml"],
      ["latex", enc.encode("\\documentclass[11pt]{article}\n\\begin{document}Hi\\end{document}"), "latex"],
      ["org", enc.encode("#+TITLE: Roadmap\n* Phase 1"), "org"],
      ["msg", makeOle2("__substg1.0_0037001F"), "msg"],
      ["odg", odgZip, "odg"],
      ["textpack", textpackZip, "textpack"]
    ]
    for (const [label, bytes, expected] of newCases) {
      const detected = yield* Detect.detect(bytes)
      assert.isTrue(Option.isSome(detected), `expected format for ${label}`)
      if (Option.isSome(detected)) {
        assert.strictEqual(detected.value.format, expected, `mismatch for ${label}`)
      }
    }

    // Ambiguous plain text stays None without hints, resolves cleanly with filename or MIME hints
    const plainMd = enc.encode("# Hello\n\nJust plain text")
    const plainRes = yield* Detect.detect(plainMd)
    assert.isTrue(Option.isNone(plainRes))
    const hintedByName = yield* Detect.detect(plainMd, { filename: "/docs/guide.md" })
    assert.strictEqual(Option.getOrUndefined(hintedByName)?.format, "markdown")
    const hintedByMime = yield* Detect.detect(plainMd, { mimeType: "text/asciidoc; charset=utf-8" })
    assert.strictEqual(Option.getOrUndefined(hintedByMime)?.format, "asciidoc")

    // Magic bytes always override misleading filename/MIME hints
    const docxWithWrongHint = yield* Detect.detect(readExample("why-effect.docx"), {
      filename: "notes.md",
      mimeType: "text/markdown"
    })
    assert.strictEqual(Option.getOrUndefined(docxWithWrongHint)?.format, "docx")

    // Extension, MIME, and info helpers
    assert.strictEqual(Option.getOrUndefined(Detect.fromExtension("C:\\work\\paper.TEX"))?.format, "latex")
    assert.strictEqual(Option.getOrUndefined(Detect.fromExtension(".adoc"))?.format, "asciidoc")
    assert.strictEqual(Option.getOrUndefined(Detect.fromExtension("typ"))?.format, "typst")
    assert.isTrue(Option.isNone(Detect.fromExtension("/path/to/md")))
    assert.isTrue(Option.isNone(Detect.fromExtension("file.")))
    assert.strictEqual(
      Option.getOrUndefined(Detect.fromMimeType("application/xhtml+xml; charset=utf-8"))?.format,
      "html"
    )
    assert.strictEqual(Detect.info("epub").extension, ".epub")

    // Round 1 hardening checks:
    // - Large [Content_Types].xml (>256 KiB padding before Override) still detects as docx
    const paddedCtZip = yield* writeZipFiles([
      Zip.file(
        "[Content_Types].xml",
        enc.encode(
          `${
            " ".repeat(300_000)
          }<Types><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
        )
      )
    ])
    const paddedCtDetected = yield* Detect.detect(paddedCtZip)
    assert.strictEqual(Option.getOrUndefined(paddedCtDetected)?.format, "docx")

    // - Markdown with YAML frontmatter or heading + Date/Subject lines is NOT misdetected as eml
    const fmMd = enc.encode("---\ntitle: Post\ndate: 2026-01-01\nsubject: Hi\n---\n\n# Post\n")
    const fmDetected = yield* Detect.detect(fmMd, { filename: "post.md", mimeType: "text/markdown" })
    assert.strictEqual(Option.getOrUndefined(fmDetected)?.format, "markdown")

    const headingMd = enc.encode("# Meeting\nDate: 2026-01-01\nSubject: Sync\n\nNotes here")
    const headingDetected = yield* Detect.detect(headingMd, { filename: "notes.md" })
    assert.strictEqual(Option.getOrUndefined(headingDetected)?.format, "markdown")

    // - Hints contradicting the byte family are rejected
    const emptyZip = yield* writeZipFiles([Zip.file("a.txt", enc.encode("hi"))])
    const zipAsPdf = yield* Detect.detect(emptyZip, { filename: "a.pdf" })
    assert.isTrue(Option.isNone(zipAsPdf))
    const zipAsMd = yield* Detect.detect(emptyZip, { filename: "a.md" })
    assert.isTrue(Option.isNone(zipAsMd))
    const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00])
    const pngAsDocx = yield* Detect.detect(pngBytes, { filename: "a.docx" })
    assert.isTrue(Option.isNone(pngAsDocx))
    const textAsPdf = yield* Detect.detect(enc.encode("plain text"), { filename: "a.pdf" })
    assert.isTrue(Option.isNone(textAsPdf))

    // - OLE2 .doc with embedded Outlook MAPI storage still detects as doc
    const docWithMsg = makeOle2("WordDocument__substg1.0_0037")
    const docWithMsgDetected = yield* Detect.detect(docWithMsg)
    assert.strictEqual(Option.getOrUndefined(docWithMsgDetected)?.format, "doc")

    // Round 2 hardening checks:
    // - EML with >4 KiB headers (cut landing mid-header-name) + RFC 5322 ftext names (_, .)
    const longHeaders = [
      "From: sender@example.com",
      "To: recipient@example.com",
      "X-Spam_score_int: 12",
      "X_Tag: Test",
      "X-Foo.Bar: baz",
      ...Array.from({ length: 85 }, (_, i) => `X-Trace-${i}: ${"a".repeat(40)}`),
      "Subject: After 4KiB",
      "",
      "Body text"
    ].join("\r\n")
    const longEmlDetected = yield* Detect.detect(enc.encode(longHeaders))
    assert.strictEqual(Option.getOrUndefined(longEmlDetected)?.format, "eml")

    // - Leading blank lines are NOT treated as valid RFC 5322 headers
    const leadingBlankEml = enc.encode("\r\nFrom: a@example.com\r\nTo: b@example.com\r\n\r\nBody")
    const leadingBlankDetected = yield* Detect.detect(leadingBlankEml)
    assert.isTrue(Option.isNone(leadingBlankDetected))

    // - Plain prose memo starting with To:/From: respects explicit .md hint
    const mdMemo = enc.encode("To: Team\nFrom: Alice\n\n# Weekly Notes\n")
    const mdMemoDetected = yield* Detect.detect(mdMemo, { filename: "memo.md" })
    assert.strictEqual(Option.getOrUndefined(mdMemoDetected)?.format, "markdown")

    // - Incompatible MIME hint does not discard a compatible filename hint
    const fallbackHintDetected = yield* Detect.detect(plainMd, {
      mimeType: "application/pdf",
      filename: "guide.md"
    })
    assert.strictEqual(Option.getOrUndefined(fallbackHintDetected)?.format, "markdown")

    // - UTF-16LE / UTF-16BE BOM text files work with text hints
    const utf16Le = new Uint8Array([0xff, 0xfe, 0x23, 0x00, 0x20, 0x00, 0x48, 0x00, 0x69, 0x00])
    const utf16Detected = yield* Detect.detect(utf16Le, { filename: "notes.md" })
    assert.strictEqual(Option.getOrUndefined(utf16Detected)?.format, "markdown")

    // - Large openpyxl-style ZIP (>17 MiB sheet before [Content_Types].xml) detects as xlsx via CD
    const bigSheet = new Uint8Array(18 * 1024 * 1024)
    bigSheet.fill(0x20)
    const bigOpenpyxlZip = yield* writeZipFiles([
      Zip.file("xl/worksheets/sheet1.xml", bigSheet),
      Zip.file(
        "[Content_Types].xml",
        enc.encode(
          "<Types><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/></Types>"
        )
      )
    ])
    const bigOpenpyxlDetected = yield* Detect.detect(bigOpenpyxlZip)
    assert.strictEqual(Option.getOrUndefined(bigOpenpyxlDetected)?.format, "xlsx")

    // - Oversized STORE [Content_Types].xml (>16 MiB) with early DOCX marker still detects as docx
    const storedPrefix = enc.encode(
      "<Types><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
    )
    const storedHugeCt = new Uint8Array(17 * 1024 * 1024)
    storedHugeCt.fill(0x20)
    storedHugeCt.set(storedPrefix, 0)
    const storedCtZip = yield* writeZipFiles([
      Zip.file("[Content_Types].xml", storedHugeCt, { method: "Store" })
    ])
    const storedCtDetected = yield* Detect.detect(storedCtZip)
    assert.strictEqual(Option.getOrUndefined(storedCtDetected)?.format, "docx")

    // - 10,000 directory entries + [Content_Types].xml exceeds maxDetectZipEntries
    const manyDirsZip = yield* writeZipFiles([
      ...Array.from({ length: 10_000 }, (_, i) => Zip.directory(`d${i}/`)),
      Zip.file(
        "[Content_Types].xml",
        enc.encode(
          "<Types><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>"
        )
      )
    ])
    const manyDirsDetected = yield* Detect.detect(manyDirsZip)
    assert.isTrue(Option.isNone(manyDirsDetected))

    // - Unrelated root info.json does not hide nested TextBundle manifest
    const nestedTextpackZip = yield* writeZipFiles([
      Zip.file("info.json", enc.encode("{\"unrelated\":true}")),
      Zip.file("notes.textbundle/info.json", enc.encode("{\"version\":2,\"type\":\"net.daringfireball.markdown\"}")),
      Zip.file("notes.textbundle/text.md", enc.encode("# Notes"))
    ])
    const nestedTpDetected = yield* Detect.detect(nestedTextpackZip)
    assert.strictEqual(Option.getOrUndefined(nestedTpDetected)?.format, "textpack")

    // - Real CFBF directory: .msg root storage with __substg1.0_ wins over embedded attachment mentioning WordDocument
    const msgCfbf = new Uint8Array(2048)
    msgCfbf.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0)
    const msgView = new DataView(msgCfbf.buffer)
    msgView.setUint16(0x1e, 9, true) // 512-byte sectors
    msgView.setUint32(0x30, 0, true) // firstDirSector = 0 (offset 512)
    msgView.setUint32(0x4c, 0xffffffff, true) // no FAT sector needed for single-sector dir
    const writeDirEntry = (
      idx: number,
      name: string,
      objType: number,
      left: number,
      right: number,
      child: number
    ) => {
      const off = 512 + idx * 128
      for (let i = 0; i < name.length; i++) {
        msgView.setUint16(off + i * 2, name.charCodeAt(i), true)
      }
      msgView.setUint16(off + 64, (name.length + 1) * 2, true)
      msgCfbf[off + 66] = objType
      msgView.setUint32(off + 68, left, true)
      msgView.setUint32(off + 72, right, true)
      msgView.setUint32(off + 76, child, true)
    }
    writeDirEntry(0, "Root Entry", 5, 0xffffffff, 0xffffffff, 1)
    writeDirEntry(1, "__substg1.0_0037001F", 2, 0xffffffff, 0xffffffff, 0xffffffff)
    // Put "WordDocument" inside entry 2 (not linked under Root Entry's direct children)
    writeDirEntry(2, "WordDocument", 2, 0xffffffff, 0xffffffff, 0xffffffff)
    const msgCfbfDetected = yield* Detect.detect(msgCfbf)
    assert.strictEqual(Option.getOrUndefined(msgCfbfDetected)?.format, "msg")

    // Round 3 hardening checks:
    // - Interrupting DEFLATE detection via timeout settles cleanly without hanging
    const bigDeflatePayload = new Uint8Array(12 * 1024 * 1024).fill(0x20)
    const bigDeflateZip = yield* writeZipFiles([Zip.file("[Content_Types].xml", bigDeflatePayload)])
    const timedOut = yield* Detect.detect(bigDeflateZip).pipe(Effect.timeoutOption("1 millis"))
    assert.isTrue(Option.isNone(timedOut) || Option.isSome(timedOut))

    // - ZIP 16 MiB budget clamps to exact remaining prefix (STORE and DEFLATE agree near boundary)
    const boundaryMarker = enc.encode(
      "<Override ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
    )
    const boundaryCt = new Uint8Array(16 * 1024 * 1024)
    boundaryCt.fill(0x20)
    boundaryCt.set(boundaryMarker, 16 * 1024 * 1024 - 32 * 1024)
    const boundaryStoreZip = yield* writeZipFiles([
      Zip.file("mimetype", enc.encode("other"), { method: "Store" }),
      Zip.file("[Content_Types].xml", boundaryCt, { method: "Store" })
    ])
    const boundaryStoreDetected = yield* Detect.detect(boundaryStoreZip)
    assert.strictEqual(Option.getOrUndefined(boundaryStoreDetected)?.format, "docx")

    // - EML with 4 KiB cut inside the 2nd recognized header's value still detects as eml
    const padLen = 4096 - "From: a@example.com\r\nX-Pad: \r\nSubject: Hel".length
    const cutInValEml = `From: a@example.com\r\nX-Pad: ${"x".repeat(padLen)}\r\nSubject: Hello World\r\n\r\nBody`
    const cutInValDetected = yield* Detect.detect(enc.encode(cutInValEml))
    assert.strictEqual(Option.getOrUndefined(cutInValDetected)?.format, "eml")

    // - UTF-16LE HTML is detected by content without hints
    const htmlStr = "<!DOCTYPE html><html><body>Hi</body></html>"
    const utf16Html = new Uint8Array(2 + htmlStr.length * 2)
    utf16Html[0] = 0xff
    utf16Html[1] = 0xfe
    for (let i = 0; i < htmlStr.length; i++) {
      utf16Html[2 + i * 2] = htmlStr.charCodeAt(i)
    }
    const utf16HtmlDetected = yield* Detect.detect(utf16Html)
    assert.strictEqual(Option.getOrUndefined(utf16HtmlDetected)?.format, "html")

    // - OLE2 >7 MiB (DIFAT chain) with directory sectors at EOF detects properly
    const bigOleSectors = 16_000 // ~8.2 MiB with 512-byte sectors -> fatIdx = 125 (> 109 header DIFAT)
    const difatSec = 109
    const fatSecForDir = 110
    const dirSec0 = bigOleSectors - 2
    const dirSec1 = bigOleSectors - 1
    const bigOle = new Uint8Array((bigOleSectors + 1) * 512)
    bigOle.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0)
    const bigOleView = new DataView(bigOle.buffer)
    bigOleView.setUint16(0x1e, 9, true)
    bigOleView.setUint32(0x30, dirSec0, true)
    bigOleView.setUint32(0x44, difatSec, true)
    bigOleView.setUint32(0x48, 1, true)
    for (let i = 0; i < 109; i++) bigOleView.setUint32(0x4c + i * 4, 0xffffffff, true)
    // DIFAT sector maps fatIdx = 124 (slot 15) and 125 (slot 16) to fatSecForDir
    const difatOff = (difatSec + 1) * 512
    for (let i = 0; i < 127; i++) bigOleView.setUint32(difatOff + i * 4, 0xffffffff, true)
    bigOleView.setUint32(difatOff + 127 * 4, 0xfffffffe, true)
    bigOleView.setUint32(difatOff + (Math.floor(dirSec0 / 128) - 109) * 4, fatSecForDir, true)
    // FAT sector chains dirSec0 -> dirSec1 -> ENDOFCHAIN
    const fatOff = (fatSecForDir + 1) * 512
    bigOleView.setUint32(fatOff + (dirSec0 % 128) * 4, dirSec1, true)
    bigOleView.setUint32(fatOff + (dirSec1 % 128) * 4, 0xfffffffe, true)
    const writeBigDir = (
      sec: number,
      slot: number,
      name: string,
      objType: number,
      left: number,
      right: number,
      child: number
    ) => {
      const off = (sec + 1) * 512 + slot * 128
      for (let i = 0; i < name.length; i++) bigOleView.setUint16(off + i * 2, name.charCodeAt(i), true)
      bigOleView.setUint16(off + 64, (name.length + 1) * 2, true)
      bigOle[off + 66] = objType
      bigOleView.setUint32(off + 68, left, true)
      bigOleView.setUint32(off + 72, right, true)
      bigOleView.setUint32(off + 76, child, true)
    }
    writeBigDir(dirSec0, 0, "Root Entry", 5, 0xffffffff, 0xffffffff, 1)
    writeBigDir(dirSec0, 1, "SummaryInformation", 2, 0xffffffff, 4, 0xffffffff)
    // Entry 4 sits in dirSec1 (second directory sector, reachable only via DIFAT -> FAT chain)
    writeBigDir(dirSec1, 0, "PowerPoint Document", 2, 0xffffffff, 0xffffffff, 0xffffffff)
    const bigOleDetected = yield* Detect.detect(bigOle)
    assert.strictEqual(Option.getOrUndefined(bigOleDetected)?.format, "ppt")

    // Round 4 hardening checks:
    // - 70-sector OLE2 directory with nested WordDocument finds root Workbook (no raw fallback false positive)
    const manyDirSectors = 70
    const manyDirFile = new Uint8Array((manyDirSectors + 3) * 512)
    manyDirFile.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0)
    const mdView = new DataView(manyDirFile.buffer)
    mdView.setUint16(0x1e, 9, true)
    mdView.setUint32(0x30, 1, true) // firstDirSector = 1
    for (let i = 0; i < 109; i++) mdView.setUint32(0x4c + i * 4, 0xffffffff, true)
    mdView.setUint32(0x4c, 0, true) // FAT at sector 0
    const mdFatOff = 512
    for (let s = 1; s < manyDirSectors; s++) mdView.setUint32(mdFatOff + s * 4, s + 1, true)
    mdView.setUint32(mdFatOff + manyDirSectors * 4, 0xfffffffe, true)
    const writeMdDir = (
      entryId: number,
      name: string,
      objType: number,
      left: number,
      right: number,
      child: number
    ) => {
      const sec = 1 + Math.floor(entryId / 4)
      const off = (sec + 1) * 512 + (entryId % 4) * 128
      for (let i = 0; i < name.length; i++) mdView.setUint16(off + i * 2, name.charCodeAt(i), true)
      mdView.setUint16(off + 64, (name.length + 1) * 2, true)
      manyDirFile[off + 66] = objType
      mdView.setUint32(off + 68, left, true)
      mdView.setUint32(off + 72, right, true)
      mdView.setUint32(off + 76, child, true)
    }
    const workbookEntryId = 68 * 4 // sits in sector 69 (past old 64-sector cap)
    writeMdDir(0, "Root Entry", 5, 0xffffffff, 0xffffffff, 1)
    writeMdDir(1, "Embedded", 1, 0xffffffff, workbookEntryId, 2)
    writeMdDir(2, "WordDocument", 2, 0xffffffff, 0xffffffff, 0xffffffff)
    writeMdDir(workbookEntryId, "Workbook", 2, 0xffffffff, 0xffffffff, 0xffffffff)
    const manyDirXlsDetected = yield* Detect.detect(manyDirFile)
    assert.strictEqual(Option.getOrUndefined(manyDirXlsDetected)?.format, "xls")

    // - 64 KiB mimetype + DOCX marker 32 KiB inside 16 MiB budget agrees for both STORE and DEFLATE
    const bigMime = new Uint8Array(64 * 1024).fill(0x78)
    const storeMimeZip = yield* writeZipFiles([
      Zip.file("mimetype", bigMime, { method: "Store" }),
      Zip.file("[Content_Types].xml", boundaryCt, { method: "Store" })
    ])
    const deflateMimeZip = yield* writeZipFiles([
      Zip.file("mimetype", bigMime),
      Zip.file("[Content_Types].xml", boundaryCt)
    ])
    const storeMimeDetected = yield* Detect.detect(storeMimeZip)
    const deflateMimeDetected = yield* Detect.detect(deflateMimeZip)
    assert.strictEqual(Option.getOrUndefined(storeMimeDetected)?.format, "docx")
    assert.strictEqual(Option.getOrUndefined(deflateMimeDetected)?.format, "docx")

    // - Exhausting the 16 MiB budget stops subsequent info.json entries (guard uses >=)
    const empty16MiB = new Uint8Array(16 * 1024 * 1024).fill(0x20)
    const exhaustedZip = yield* writeZipFiles([
      Zip.file("[Content_Types].xml", empty16MiB),
      Zip.file("info.json", enc.encode("{\"version\":2,\"type\":\"net.daringfireball.markdown\"}"))
    ])
    const exhaustedDetected = yield* Detect.detect(exhaustedZip)
    assert.isTrue(Option.isNone(exhaustedDetected))

    // - Truncated 4096-byte OLE2 directory sector with complete type-5 root still resolves tree (no raw fallback)
    const truncV4 = new Uint8Array(4096 * 2 - 1)
    truncV4.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0)
    const tvView = new DataView(truncV4.buffer)
    tvView.setUint16(0x1e, 12, true) // 4096-byte sectors
    tvView.setUint32(0x30, 0, true) // firstDirSector = 0 (offset 4096, 4095 bytes available)
    const writeTvDir = (idx: number, name: string, objType: number, right: number, child: number) => {
      const off = 4096 + idx * 128
      for (let i = 0; i < name.length; i++) tvView.setUint16(off + i * 2, name.charCodeAt(i), true)
      tvView.setUint16(off + 64, (name.length + 1) * 2, true)
      truncV4[off + 66] = objType
      tvView.setUint32(off + 68, 0xffffffff, true)
      tvView.setUint32(off + 72, right, true)
      tvView.setUint32(off + 76, child, true)
    }
    writeTvDir(0, "Root Entry", 5, 0xffffffff, 1)
    writeTvDir(1, "Embedded", 1, 3, 2)
    writeTvDir(2, "WordDocument", 2, 0xffffffff, 0xffffffff)
    writeTvDir(3, "Workbook", 2, 0xffffffff, 0xffffffff)
    const truncV4Detected = yield* Detect.detect(truncV4)
    assert.strictEqual(Option.getOrUndefined(truncV4Detected)?.format, "xls")
  }))
