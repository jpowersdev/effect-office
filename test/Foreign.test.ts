import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Detect from "../src/Detect.ts"
import * as Docx from "../src/Docx.ts"
import * as Eml from "../src/Eml.ts"
import * as Epub from "../src/Epub.ts"
import * as Ical from "../src/Ical.ts"
import { inspectImage } from "../src/internal/images.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Mbox from "../src/Mbox.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Vcard from "../src/Vcard.ts"
import * as Xlsx from "../src/Xlsx.ts"
import { changedParts, fixture } from "./utils.ts"

const chunkBytes = (bytes: Uint8Array, size: number): ReadonlyArray<Uint8Array> => {
  const chunks: Array<Uint8Array> = []
  for (let i = 0; i < bytes.length; i += size) {
    chunks.push(bytes.subarray(i, Math.min(bytes.length, i + size)))
  }
  return chunks
}

it.layer(NodeServices.layer)("Foreign fixtures", (it) => {
  it.effect("detects all foreign archive, binary, and text fixtures", () =>
    Effect.gen(function*() {
      const cases: ReadonlyArray<readonly [string, Detect.FormatId]> = [
        ["foreign/ffc.docx", "docx"],
        ["foreign/ffc.xlsx", "xlsx"],
        ["foreign/ffc.odt", "odt"],
        ["foreign/ffc.ods", "ods"],
        ["foreign/ffc.pdf", "pdf"],
        ["foreign/tika-master-footer.odp", "odp"],
        ["foreign/tika-epub.epub", "epub"],
        ["foreign/tika-epub-xml-ext.epub", "epub"],
        ["foreign/pandoc-sample.epub", "epub"],
        ["foreign/pandoc-sample.odt", "odt"],
        ["foreign/tika-rfc822-multipart.eml", "eml"],
        ["foreign/tika-rfc822-cc-bcc.eml", "eml"],
        ["foreign/tika-complex.mbox", "mbox"],
        ["foreign/tika-single.mbox", "mbox"],
        ["foreign/ical-america-ny.ics", "ics"],
        ["foreign/ical-alarm-google.ics", "ics"],
        ["foreign/ical-unicode.ics", "ics"],
        ["foreign/ical-bom.ics", "ics"],
        ["foreign/vcard-rfc6350.vcf", "vcf"],
        ["foreign/vcard-gmail-list.vcf", "vcf"],
        ["foreign/vcard-gmail-single.vcf", "vcf"],
        ["foreign/vcard-outlook.vcf", "vcf"]
      ]
      for (const [path, expected] of cases) {
        const bytes = yield* fixture(path)
        const detected = yield* Detect.detect(bytes)
        assert.strictEqual(Option.getOrUndefined(detected)?.format, expected, `Expected ${path} -> ${expected}`)
      }
    }))

  it.effect("decodes, preserves, and converts foreign Word and Excel files from file-format-commons", () =>
    Effect.gen(function*() {
      const docxBytes = yield* fixture("foreign/ffc.docx")
      const doc = yield* Docx.decode(docxBytes)
      assert.isTrue(Docx.nodes(doc).length > 0)
      const untouchedDocx = yield* Docx.encode(doc)
      const docxChanged = yield* changedParts(docxBytes, untouchedDocx)
      assert.deepStrictEqual(docxChanged, [])
      const md = doc.pipe(Convert.docxToMarkdown, Markdown.encodeString)
      assert.isTrue(Str.includes("file format commons")(md))

      const xlsxBytes = yield* fixture("foreign/ffc.xlsx")
      const wb = yield* Xlsx.decode(xlsxBytes)
      const sheet = Xlsx.sheetNames(wb)[0]!
      assert.isTrue(Xlsx.rows(wb, sheet).length > 0)
      const csv = yield* Xlsx.toCsv(wb, sheet)
      assert.isTrue(csv.length > 0)
      const mdTable = wb.pipe(Convert.xlsxSheetToMarkdown(sheet), Markdown.encodeString)
      assert.isTrue(Str.includes("|")(mdTable))
    }))

  it.effect("decodes, edits, converts, and round-trips foreign ODT, ODS, and ODP archives", () =>
    Effect.gen(function*() {
      const ffcOdt = yield* fixture("foreign/ffc.odt")
      const odt = yield* Odt.decode(ffcOdt)
      assert.isTrue(Odt.nodes(odt).length > 0)
      const odtEdited = Odt.replaceText(odt, "commons", "COMMONS")
      const odtResaved = yield* Odt.encode(odtEdited)
      const odtReopened = yield* Odt.decode(odtResaved)
      assert.isTrue(odtReopened.pipe(Odt.nodes, Arr.some((n) => Str.includes("COMMONS")(n.text))))

      const pandocOdt = yield* fixture("foreign/pandoc-sample.odt")
      const pOdt = yield* Odt.decode(pandocOdt)
      const pMd = pOdt.pipe(Convert.odtToMarkdown, Markdown.encodeString)
      assert.isTrue(Str.includes("# Chapter One")(pMd))
      assert.isTrue(Str.includes("Latency")(pMd))
      assert.isTrue(Str.includes("Chapter Two")(pMd))

      const ffcOds = yield* fixture("foreign/ffc.ods")
      const ods = yield* Ods.decode(ffcOds)
      const firstSheet = Ods.sheetNames(ods)[0]!
      assert.isTrue(Ods.rows(ods, firstSheet).length > 0)
      const odsCsv = yield* Ods.toCsv(ods, firstSheet)
      assert.isTrue(odsCsv.length > 0)
      const odsMd = ods.pipe(Convert.odsSheetToMarkdown(firstSheet), Markdown.encodeString)
      assert.isTrue(Str.includes("|")(odsMd))
      const odsSaved = yield* Ods.encode(ods)
      const odsReopened = yield* Ods.decode(odsSaved)
      assert.deepStrictEqual(Ods.sheetNames(odsReopened), Ods.sheetNames(ods))

      const tikaOdp = yield* fixture("foreign/tika-master-footer.odp")
      const odp = yield* Odp.decode(tikaOdp)
      assert.isTrue(Odp.nodes(odp).length >= 1)
      const odpAppended = Odp.append(odp, [Odp.slide({ title: "Added Slide", body: ["Foreign ODP check"] })])
      const odpSaved = yield* Odp.encode(odpAppended)
      const odpReopened = yield* Odp.decode(odpSaved)
      assert.strictEqual(Odp.nodes(odpReopened).length, Odp.nodes(odp).length + 1)
      assert.strictEqual(Odp.nodes(odpReopened)[Odp.nodes(odp).length]!.title, "Added Slide")
    }))

  it.effect("decodes, converts, and round-trips foreign EPUB 2 and EPUB 3 archives", () =>
    Effect.gen(function*() {
      const tikaEpub = yield* fixture("foreign/tika-epub.epub")
      const book1 = yield* Epub.decode(tikaEpub)
      assert.strictEqual(book1.metadata.author, "Bart Hanssens")
      assert.isTrue(book1.chapters.length >= 2)
      assert.isTrue(book1.assets.length >= 1)
      const reencoded1 = yield* Epub.encode(book1)
      const reopened1 = yield* Epub.decode(reencoded1)
      assert.strictEqual(reopened1.chapters.length, book1.chapters.length)

      const tikaXmlExt = yield* fixture("foreign/tika-epub-xml-ext.epub")
      const book2 = yield* Epub.decode(tikaXmlExt)
      assert.strictEqual(book2.metadata.title, "1984")
      assert.strictEqual(book2.chapters.length, 2)

      const pandocEpub = yield* fixture("foreign/pandoc-sample.epub")
      const book3 = yield* Epub.decode(pandocEpub)
      assert.strictEqual(book3.metadata.title, "Pandoc Interop Fixture")
      assert.strictEqual(book3.metadata.author, "Effect Office Test Suite")
      const md = book3.pipe(Convert.epubToMarkdown, Markdown.encodeString)
      assert.isTrue(Str.includes("Chapter One")(md))
      assert.isTrue(Str.includes("**bold**")(md))
      assert.isTrue(Str.includes("~~strike~~")(md))
      assert.isTrue(Str.includes("Chapter Two")(md))
    }))

  it.effect("decodes foreign PDFs including spaced ToUnicode CMaps, UTF-16BE metadata, and rejects encrypted PDFs", () =>
    Effect.gen(function*() {
      const ffcPdfBytes = yield* fixture("foreign/ffc.pdf")
      const ffcPdf = yield* Pdf.decode(ffcPdfBytes)
      assert.strictEqual(Pdf.pages(ffcPdf).length, 1)
      const ffcText = yield* Pdf.text(ffcPdf)
      assert.isTrue(Str.includes("format")(ffcText))
      assert.isTrue(Str.includes("commons")(ffcText))
      assert.isTrue(Str.includes("pdf")(ffcText))

      const stdFontsBytes = yield* fixture("foreign/pdflib-standard-fonts.pdf")
      const stdFonts = yield* Pdf.decode(stdFontsBytes)
      assert.strictEqual(Pdf.pages(stdFonts).length, 5)
      const stdText = yield* Pdf.text(stdFonts)
      assert.isTrue(Str.includes("Standard 14 Fonts Demo")(stdText))

      const metaBytes = yield* fixture("foreign/pdflib-just-metadata.pdf")
      const metaPdf = yield* Pdf.decode(metaBytes)
      assert.strictEqual(Pdf.pages(metaPdf).length, 1)
      assert.isTrue(Str.includes("€")(metaPdf.metadata.title ?? ""))
      assert.isTrue(Str.includes("你怎么敢")(metaPdf.metadata.author ?? ""))
      assert.isTrue(Str.includes("你怎么敢")(metaPdf.metadata.subject ?? ""))

      const merged = Pdf.merge([ffcPdf, stdFonts])
      const mergedBytes = yield* Pdf.encode(merged)
      const reopenedMerged = yield* Pdf.decode(mergedBytes)
      assert.strictEqual(Pdf.pages(reopenedMerged).length, 6)

      const encryptedBytes = yield* fixture("foreign/pdflib-encrypted.pdf")
      const err = yield* Effect.flip(Pdf.decode(encryptedBytes))
      assert.strictEqual(err.reason._tag, "Unsupported")
    }))

  it.effect("embeds foreign JPEG and PNG images across Docx, Pptx, Pdf, and Convert", () =>
    Effect.gen(function*() {
      const jpgBytes = yield* fixture("foreign/ffc.jpg")
      const pngBytes = yield* fixture("foreign/ffc.png")
      const jpgInfo = inspectImage(jpgBytes)
      const pngInfo = inspectImage(pngBytes)
      assert.strictEqual(jpgInfo.extension, "jpeg")
      assert.isTrue(jpgInfo.width > 0 && jpgInfo.height > 0)
      assert.strictEqual(pngInfo.extension, "png")
      assert.isTrue(pngInfo.width > 0 && pngInfo.height > 0)

      const docx = Docx.empty.pipe(Docx.append([
        Docx.paragraph("Images"),
        Docx.image(jpgBytes, { width: 120, alt: "Foreign JPEG" }),
        Docx.image(pngBytes, { width: 120, alt: "Foreign PNG" })
      ]))
      const docxBytes = yield* Docx.encode(docx)
      const reopenedDocx = yield* Docx.decode(docxBytes)
      assert.strictEqual(Docx.nodes(reopenedDocx).length, 3)

      const pdfFromDocx = Convert.docxToPdf(reopenedDocx)
      const pdfBytes = yield* Pdf.encode(pdfFromDocx)
      const reopenedPdf = yield* Pdf.decode(pdfBytes)
      assert.isTrue(Pdf.pages(reopenedPdf).length >= 1)

      const epubFromDocx = Convert.docxToEpub(reopenedDocx)
      assert.strictEqual(epubFromDocx.assets.length, 2)
      const epubBytes = yield* Epub.encode(epubFromDocx)
      const reopenedEpub = yield* Epub.decode(epubBytes)
      assert.strictEqual(reopenedEpub.assets.length, 2)

      const deck = Pptx.empty.pipe(Pptx.append([
        Pptx.slide("Blank", {
          shapes: [Pptx.image(jpgBytes, { x: 1, y: 1, width: 3 })]
        })
      ]))
      const pptxBytes = yield* Pptx.encode(deck)
      const reopenedDeck = yield* Pptx.decode(pptxBytes)
      assert.strictEqual(Pptx.nodes(reopenedDeck).length, 1)
    }))

  it.effect("decodes and round-trips foreign EML and MBOX fixtures including tiny streaming chunks", () =>
    Effect.gen(function*() {
      const multipartBytes = yield* fixture("foreign/tika-rfc822-multipart.eml")
      const eml1 = yield* Eml.decode(multipartBytes)
      assert.strictEqual(Eml.subject(eml1), "Test Multi Part Message")
      assert.isDefined(Eml.text(eml1))
      assert.isDefined(Eml.html(eml1))
      assert.strictEqual(Eml.attachments(eml1).length, 1)

      const ccBccBytes = yield* fixture("foreign/tika-rfc822-cc-bcc.eml")
      const eml2 = yield* Eml.decode(ccBccBytes)
      assert.strictEqual(Eml.from(eml2), "beth.apollo@enron.com")
      assert.isTrue(Str.includes("Arthur Andersen")(Eml.subject(eml2) ?? ""))

      const complexMbox = yield* fixture("foreign/tika-complex.mbox")
      const fromDecode = yield* Mbox.decode(complexMbox).pipe(Stream.runCollect)
      const fromTinyChunks = yield* Stream.fromIterable(chunkBytes(complexMbox, 17)).pipe(
        Mbox.decodeStream,
        Stream.runCollect
      )
      const fromChannel = yield* Stream.fromIterable(chunkBytes(complexMbox, 23)).pipe(
        Stream.pipeThroughChannel(Mbox.decodeChannel()),
        Stream.runCollect
      )
      assert.strictEqual(fromDecode.length, fromTinyChunks.length)
      assert.strictEqual(fromDecode.length, fromChannel.length)
      assert.strictEqual(Eml.subject(fromDecode[0]!.email), "xxxxxxx")

      const singleMbox = yield* fixture("foreign/tika-single.mbox")
      const singleEntries = yield* Mbox.decode(singleMbox).pipe(Stream.runCollect)
      assert.strictEqual(singleEntries.length, 1)
      assert.isTrue(Str.includes("<html>")(Eml.html(singleEntries[0]!.email) ?? ""))
    }))

  it.effect("decodes, preserves unknown components, and round-trips foreign ICS and VCF fixtures", () =>
    Effect.gen(function*() {
      const nyBytes = yield* fixture("foreign/ical-america-ny.ics")
      const nyCal = yield* Ical.decode(nyBytes)
      assert.strictEqual(Ical.events(nyCal).length, 1)
      assert.strictEqual(Ical.events(nyCal)[0]!.summary, "an event with a custom tz name")
      const nySaved = Ical.encodeString(nyCal)
      assert.isTrue(Str.includes("BEGIN:VTIMEZONE")(nySaved))
      assert.isTrue(Str.includes("TZID:custom_America/New_York")(nySaved))

      const alarmBytes = yield* fixture("foreign/ical-alarm-google.ics")
      const alarmCal = yield* Ical.decode(alarmBytes)
      assert.strictEqual(Ical.events(alarmCal)[0]!.summary, "event with alarms")
      assert.isTrue(alarmCal.pipe(Ical.encodeString, Str.includes("BEGIN:VALARM")))

      const unicodeBytes = yield* fixture("foreign/ical-unicode.ics")
      const unicodeCal = yield* Ical.decode(unicodeBytes)
      assert.strictEqual(Ical.events(unicodeCal).length, 3)
      assert.isTrue(Str.includes("ÄÖÜ äöü €")(Ical.events(unicodeCal)[0]!.summary ?? ""))

      const bomBytes = yield* fixture("foreign/ical-bom.ics")
      const bomCal = yield* Ical.decode(bomBytes)
      assert.strictEqual(Ical.events(bomCal).length, 0)

      const rfc6350Bytes = yield* fixture("foreign/vcard-rfc6350.vcf")
      const rfc6350 = yield* Vcard.decode(rfc6350Bytes)
      assert.strictEqual(Vcard.contacts(rfc6350)[0]!.fullName, "Simon Perreault")

      const gmailListBytes = yield* fixture("foreign/vcard-gmail-list.vcf")
      const gmailList = yield* Vcard.decode(gmailListBytes)
      assert.deepStrictEqual(
        gmailList.pipe(Vcard.contacts, Arr.map((c) => c.fullName)),
        ["Arnold Smith", "Chris Beatle", "Doug White"]
      )

      const gmailSingleBytes = yield* fixture("foreign/vcard-gmail-single.vcf")
      const gmailSingle = yield* Vcard.decode(gmailSingleBytes)
      assert.strictEqual(Vcard.contacts(gmailSingle)[0]!.fullName, "Greg Dartmouth")

      const outlookBytes = yield* fixture("foreign/vcard-outlook.vcf")
      const outlook = yield* Vcard.decode(outlookBytes)
      const contact = Vcard.contacts(outlook)[0]!
      assert.strictEqual(contact.fullName, "John Doe III")
      assert.strictEqual(contact.emails[0]!.value, "jdoe@hotmail.com")
      assert.strictEqual(contact.phones.length, 4)
      const outlookEncoded = yield* Vcard.encode(outlook)
      const outlookRoundTripped = yield* Vcard.decode(outlookEncoded)
      assert.strictEqual(Vcard.contacts(outlookRoundTripped)[0]!.fullName, "John Doe III")
    }))
})
