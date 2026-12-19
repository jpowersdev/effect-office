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
  }))
