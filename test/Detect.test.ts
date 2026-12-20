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
    const readExample = (name: string) => new Uint8Array(fs.readFileSync(`${import.meta.dirname}/../examples/${name}`))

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
  }))
