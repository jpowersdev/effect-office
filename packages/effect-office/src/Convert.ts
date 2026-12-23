/**
 * Cross-format document conversions across Markdown, HTML, Word (`.docx`),
 * PowerPoint (`.pptx`), Excel (`.xlsx`), EPUB (`.epub`), OpenDocument
 * (`.odt`, `.ods`, `.odp`), CSV, and PDF.
 *
 * Conversions pass through an internal semantic document representation
 * (headings, paragraphs, bold, italic, strikethrough, inline code, links,
 * images, notes, code blocks, blockquotes, nested lists, tables, rules, and metadata).
 * Unlike native format edits (`Docx.flatMap`, `Pdf.flatMap`), cross-format
 * conversion is lossy: page layout, custom styles, headers/footers, comments,
 * and arbitrary CSS are not preserved.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Csv from "effect/encoding/Csv"
import { dual } from "effect/Function"
import * as Option from "effect/Option"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import * as Detect from "./Detect.ts"
import * as Document from "./Document.ts"
import * as Docx from "./Docx.ts"
import * as Eml from "./Eml.ts"
import * as Epub from "./Epub.ts"
import type { Hyphenator } from "./Hyphenation.ts"
import { appendDocx, readDocx, writeDocx } from "./internal/docxIr.ts"
import { readEpub, writeEpub } from "./internal/epubIr.ts"
import { type HtmlTheme as InternalHtmlTheme, readHtml, writeHtml } from "./internal/html.ts"
import { tryInspectImage } from "./internal/images.ts"
import { readMarkdown, writeMarkdown } from "./internal/markdownIr.ts"
import { depthExceededDocs } from "./internal/markdownState.ts"
import { readOdp, readOdt, writeOdt } from "./internal/odfIr.ts"
import { writePdf } from "./internal/pdfIr.ts"
import { readPptx } from "./internal/pptxIr.ts"
import { makeTabularBudget, readCsv, readOdsSheet, readXlsxSheet } from "./internal/tabularIr.ts"
import { decodeText, utf8Encode } from "./internal/text.ts"
import { child, childrenNamed } from "./internal/xml.ts"
import * as Markdown from "./Markdown.ts"
import * as Odp from "./Odp.ts"
import * as Ods from "./Ods.ts"
import * as Odt from "./Odt.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"
import * as Opc from "./Opc.ts"
import * as Pdf from "./Pdf.ts"
import * as Pptx from "./Pptx.ts"
import * as Xlsx from "./Xlsx.ts"

/**
 * Custom styling tokens for email-safe inline HTML emitted by `Convert.*ToHtml`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type HtmlTheme = InternalHtmlTheme

/**
 * Options for HTML output in `Convert.*ToHtml`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface HtmlOptions {
  readonly standalone?: boolean | undefined
  readonly styled?: boolean | undefined
  readonly title?: string | undefined
  readonly theme?: HtmlTheme | undefined
}

/**
 * Options for PDF output in `Convert.*ToPdf`.
 *
 * **Example** (Hyphenating a converted document)
 *
 * ```ts import.meta.vitest
 * import { Convert, Hyphenation, Pdf } from "@jpowersdev/effect-office"
 *
 * const pdf = Convert.htmlToPdf("<p>Hello</p>", { hyphenate: Hyphenation.english })
 * Pdf.pages(pdf).length // => 1
 * ```
 *
 * @stability experimental
 * @category models
 * @since 0.8.0
 */
export interface PdfOptions {
  /** Hyphenates paragraphs, lists and tables, but not headings and code. */
  readonly hyphenate?: Hyphenator | undefined
}

/**
 * Metadata options for EPUB output in `Convert.*ToEpub`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface EpubOptions {
  readonly title?: string | undefined
  readonly author?: string | undefined
  readonly language?: string | undefined
}

// -- From Markdown ----------------------------------------------------------

/**
 * Converts a Markdown document into a styled Word (`Docx.Document`).
 *
 * **Details**
 *
 * Lossy conversion: Markdown headings, lists, blockquotes, code blocks, tables,
 * links, and inline formatting map to built-in Word styles. URL-only images
 * cannot be fetched during a pure conversion and render as italic alt text.
 *
 * @stability experimental
 * @category Markdown
 * @since 0.1.0
 */
export const markdownToDocx = (doc: Markdown.Document): Docx.Document => doc.pipe(readMarkdown, writeDocx)

/**
 * Appends a Markdown document onto an existing Word document or template,
 * reusing the template's own `Normal`, `Title`, and `heading` styles.
 *
 * **Details**
 *
 * Lossy conversion: preserves the target document's margins, headers/footers,
 * and existing styles while adding only missing helper styles (`Callout`,
 * `Code Block`, `Table Text`, `Code`). URL-only images render as italic alt
 * text.
 *
 * @stability experimental
 * @category Markdown
 * @since 0.1.0
 */
export const appendMarkdownToDocx: {
  (markdown: Markdown.Document): (target: Docx.Document) => Docx.Document
  (target: Docx.Document, markdown: Markdown.Document): Docx.Document
} = dual(
  2,
  (target: Docx.Document, markdown: Markdown.Document): Docx.Document => appendDocx(target, readMarkdown(markdown))
)

/**
 * Converts a Markdown document into a paginated `Pdf.Document`.
 *
 * **Details**
 *
 * Lossy conversion: maps semantic blocks onto auto-paginated PDF layout
 * primitives using standard built-in fonts (`WinAnsiEncoding`). Standalone
 * link paragraphs emit clickable URI annotations; mixed inline styles within
 * a paragraph flatten to plain text, and URL-only images render as alt text.
 *
 * @stability experimental
 * @category Markdown
 * @since 0.1.0
 */
export const markdownToPdf: {
  (options: PdfOptions): (doc: Markdown.Document) => Pdf.Document
  (doc: Markdown.Document, options?: PdfOptions): Pdf.Document
} = dual(
  (args) => Predicate.isTagged(args[0], "Markdown"),
  (doc: Markdown.Document, options?: PdfOptions): Pdf.Document => writePdf(readMarkdown(doc), options)
)

/**
 * Converts a Markdown document into escaped semantic HTML.
 *
 * **Details**
 *
 * Emits a bare semantic HTML fragment by default (`<h1>`–`<h6>`, `<p>`,
 * `<ul>`/`<ol>`, `<blockquote>`, `<pre><code>`, `<table>`, `<hr>`, `<strong>`,
 * `<em>`, `<code>`, `<a>`, `<img>`). Pass `{ styled: true }` for email-safe
 * inline styles or `{ standalone: true }` for a full `<!doctype html>` document.
 *
 * @stability experimental
 * @category Markdown
 * @since 0.1.0
 */
export const markdownToHtml: {
  (options: HtmlOptions): (doc: Markdown.Document) => string
  (doc: Markdown.Document, options?: HtmlOptions): string
} = dual(
  (args) => Predicate.isTagged(args[0], "Markdown"),
  (doc: Markdown.Document, options?: HtmlOptions): string => writeHtml(readMarkdown(doc), options)
)

// -- From Docx --------------------------------------------------------------

/**
 * Converts a Word (`Docx.Document`) into a Markdown document.
 *
 * **Details**
 *
 * Lossy conversion: preserves document structure (headings, paragraphs, bold,
 * italic, strikethrough, inline code, hyperlinks, footnotes, endnotes, lists,
 * blockquotes, code blocks, tables, horizontal rules, and image references). Drops page layout,
 * margins, custom styles, colors, headers/footers, comments, bookmarks, and
 * nested list hierarchy (flattened into Markdown list items).
 *
 * @stability experimental
 * @category Docx
 * @since 0.1.0
 */
export const docxToMarkdown = (doc: Docx.Document): Markdown.Document => doc.pipe(readDocx, writeMarkdown)

/**
 * Converts a Word (`Docx.Document`) into escaped semantic HTML.
 *
 * **Details**
 *
 * Lossy conversion: extracts semantic document structure (including nested
 * lists, strikethrough, and hyperlinks) into bare HTML tags by default, or
 * inline-styled/standalone HTML when configured via `options`. The text of a text
 * box follows the paragraph it is anchored in, and footnotes and endnotes are
 * numbered in a list at the end. Drops Word page
 * setup, custom styles, colors, headers/footers, comments, and tracked
 * deletions. Embedded image references emit `<img src="word/media/...">`.
 *
 * @stability experimental
 * @category Docx
 * @since 0.1.0
 */
export const docxToHtml: {
  (options: HtmlOptions): (doc: Docx.Document) => string
  (doc: Docx.Document, options?: HtmlOptions): string
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  (doc: Docx.Document, options?: HtmlOptions): string => writeHtml(readDocx(doc), options)
)

/**
 * Converts a Word (`Docx.Document`) into a paginated `Pdf.Document`.
 *
 * **Details**
 *
 * Lossy conversion: extracts semantic blocks and embedded PNG/JPEG images from
 * the Word document and renders them with auto-paginated PDF layout blocks and
 * standard built-in fonts. Original Word typography, page layout,
 * headers/footers, column widths, and inline hyperlinks are not preserved.
 *
 * @stability experimental
 * @category Docx
 * @since 0.1.0
 */
export const docxToPdf: {
  (options: PdfOptions): (doc: Docx.Document) => Pdf.Document
  (doc: Docx.Document, options?: PdfOptions): Pdf.Document
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  (doc: Docx.Document, options?: PdfOptions): Pdf.Document => writePdf(readDocx(doc), options)
)

// -- From HTML --------------------------------------------------------------

/**
 * Converts semantic HTML into a Markdown document.
 *
 * **Details**
 *
 * Lossy conversion: reads document structure (`h1`–`h6`, `p`, `pre`/`code`,
 * `blockquote`, `ul`/`ol`/`li`, `table`, `hr`, `strong`/`b`, `em`/`i`,
 * `del`/`s`, `code`, `a`, `img`, `br`) and strips `<head>`, `<script>`,
 * `<style>`, CSS, classes, layout containers (`div`/`section`), and
 * `colspan`/`rowspan`. Nested lists flatten to canonical Markdown.
 *
 * @stability experimental
 * @category HTML
 * @since 0.1.0
 */
export const htmlToMarkdown = (html: string): Markdown.Document => writeMarkdown(readHtml(html))

/**
 * Converts semantic HTML into a styled Word (`Docx.Document`).
 *
 * **Details**
 *
 * Lossy conversion: strips CSS, classes, `<script>`, `<style>`, and layout
 * wrappers, mapping semantic HTML blocks onto Word styles. Embedded
 * `data:image/png;base64,...` and `data:image/jpeg;base64,...` images are
 * embedded as Word drawings; remote image URLs render as italic alt text.
 *
 * @stability experimental
 * @category HTML
 * @since 0.1.0
 */
export const htmlToDocx = (html: string): Docx.Document => writeDocx(readHtml(html))

/**
 * Appends semantic HTML onto an existing Word document or template, reusing
 * the template's own `Normal`, `Title`, and `heading` styles.
 *
 * **Details**
 *
 * Lossy conversion: strips CSS, classes, `<script>`, `<style>`, and layout
 * wrappers while preserving the target document's styles, margins, and
 * headers/footers.
 *
 * @stability experimental
 * @category HTML
 * @since 0.1.0
 */
export const appendHtmlToDocx: {
  (html: string): (target: Docx.Document) => Docx.Document
  (target: Docx.Document, html: string): Docx.Document
} = dual(2, (target: Docx.Document, html: string): Docx.Document => appendDocx(target, readHtml(html)))

/**
 * Converts semantic HTML into a paginated `Pdf.Document`.
 *
 * **Details**
 *
 * Lossy conversion: strips CSS, classes, `<script>`, `<style>`, and layout
 * wrappers, rendering semantic blocks across auto-paginated PDF pages with
 * standard built-in fonts. Embedded `data:image/...;base64,...` PNG/JPEG images
 * are rendered; remote image URLs and inline link targets flatten to text.
 *
 * @stability experimental
 * @category HTML
 * @since 0.1.0
 */
export const htmlToPdf: {
  (options: PdfOptions): (html: string) => Pdf.Document
  (html: string, options?: PdfOptions): Pdf.Document
} = dual(
  (args) => typeof args[0] === "string",
  (html: string, options?: PdfOptions): Pdf.Document => writePdf(readHtml(html), options)
)

// -- From Pptx & Xlsx -------------------------------------------------------

/**
 * Extracts slide titles, bullet lists, text boxes, tables, and speaker notes
 * from a PowerPoint presentation into a Markdown document.
 *
 * **Details**
 *
 * Lossy conversion: drops slide coordinates, colors, backgrounds, animations,
 * and visual styling, separating slides with horizontal rules (`---`).
 *
 * @stability experimental
 * @category Pptx
 * @since 0.1.0
 */
export const pptxToMarkdown = (presentation: Pptx.Presentation): Markdown.Document =>
  presentation.pipe(readPptx, writeMarkdown)

/**
 * Extracts slide titles, bullet lists, text boxes, tables, and speaker notes
 * from a PowerPoint presentation into escaped semantic HTML.
 *
 * **Details**
 *
 * Lossy conversion: drops slide coordinates, colors, backgrounds, animations,
 * and visual styling, separating slides with `<hr>`.
 *
 * @stability experimental
 * @category Pptx
 * @since 0.1.0
 */
export const pptxToHtml: {
  (options: HtmlOptions): (presentation: Pptx.Presentation) => string
  (presentation: Pptx.Presentation, options?: HtmlOptions): string
} = dual(
  (args) => Predicate.isTagged(args[0], "Presentation"),
  (presentation: Pptx.Presentation, options?: HtmlOptions): string => writeHtml(readPptx(presentation), options)
)

/**
 * Converts one worksheet of an Excel workbook into a Markdown table document.
 *
 * **Details**
 *
 * Lossy conversion: exports cached cell values (using the first row as table
 * headers and right-aligning numeric columns). Drops formulas, number formats,
 * colors, borders, column widths, and merged cell spans.
 *
 * @stability experimental
 * @category Xlsx
 * @since 0.1.0
 */
export const xlsxSheetToMarkdown: {
  (sheet: string): (workbook: Xlsx.Workbook) => Markdown.Document
  (workbook: Xlsx.Workbook, sheet: string): Markdown.Document
} = dual(
  2,
  (workbook: Xlsx.Workbook, sheet: string): Markdown.Document => writeMarkdown(readXlsxSheet(workbook, sheet))
)

/**
 * Converts one worksheet of an Excel workbook into an escaped semantic HTML
 * table.
 *
 * **Details**
 *
 * Lossy conversion: exports cached cell values (using the first row as `<th>`
 * headers and right-aligning numeric columns). Drops formulas, number formats,
 * colors, borders, column widths, and merged cell spans.
 *
 * @stability experimental
 * @category Xlsx
 * @since 0.1.0
 */
export const xlsxSheetToHtml: {
  (sheet: string, options?: HtmlOptions): (workbook: Xlsx.Workbook) => string
  (workbook: Xlsx.Workbook, sheet: string, options?: HtmlOptions): string
} = dual(
  (args) => typeof args[0] !== "string",
  (workbook: Xlsx.Workbook, sheet: string, options?: HtmlOptions): string =>
    writeHtml(readXlsxSheet(workbook, sheet), options)
)

// -- EPUB bridges -----------------------------------------------------------

/**
 * Converts a Markdown document into an EPUB 3 `Epub.Book`, splitting top-level
 * headings (`#` / `##`) into chapters when multiple sections are present.
 *
 * **Details**
 *
 * Lossy conversion: URL-only images are preserved as `<img src="...">` tags
 * without fetching remote bytes.
 *
 * @stability experimental
 * @category EPUB
 * @since 0.1.0
 */
export const markdownToEpub: {
  (options: EpubOptions): (doc: Markdown.Document) => Epub.Book
  (doc: Markdown.Document, options?: EpubOptions): Epub.Book
} = dual(
  (args) => Predicate.isTagged(args[0], "Markdown"),
  (doc: Markdown.Document, options?: EpubOptions): Epub.Book => writeEpub(readMarkdown(doc), options)
)

/**
 * Converts a Word (`Docx.Document`) into an EPUB 3 `Epub.Book`, bundling
 * embedded PNG/JPEG images as EPUB assets.
 *
 * **Details**
 *
 * Lossy conversion: extracts semantic blocks and embedded images while
 * dropping Word page setup, custom styles, headers/footers, and comments.
 *
 * @stability experimental
 * @category EPUB
 * @since 0.1.0
 */
export const docxToEpub: {
  (options: EpubOptions): (doc: Docx.Document) => Epub.Book
  (doc: Docx.Document, options?: EpubOptions): Epub.Book
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  (doc: Docx.Document, options?: EpubOptions): Epub.Book => writeEpub(readDocx(doc), options)
)

/**
 * Converts an EPUB `Epub.Book` into a Markdown document, separating chapters
 * with horizontal rules (`---`).
 *
 * **Details**
 *
 * Lossy conversion: strips EPUB CSS, navigation wrappers, and presentation
 * attributes while keeping chapter headings, paragraphs, lists, links, and
 * tables.
 *
 * @stability experimental
 * @category EPUB
 * @since 0.1.0
 */
export const epubToMarkdown = (book: Epub.Book): Markdown.Document => book.pipe(readEpub, writeMarkdown)

/**
 * Converts an EPUB `Epub.Book` into escaped semantic HTML, separating chapters
 * with `<hr>`.
 *
 * **Details**
 *
 * Lossy conversion: strips EPUB stylesheets and layout wrappers, emitting clean
 * semantic HTML (or styled/standalone HTML when configured via `options`).
 *
 * @stability experimental
 * @category EPUB
 * @since 0.1.0
 */
export const epubToHtml: {
  (options: HtmlOptions): (book: Epub.Book) => string
  (book: Epub.Book, options?: HtmlOptions): string
} = dual(
  (args) => Predicate.isTagged(args[0], "Book"),
  (book: Epub.Book, options?: HtmlOptions): string => writeHtml(readEpub(book), options)
)

/**
 * Converts an EPUB `Epub.Book` into a paginated `Pdf.Document`.
 *
 * @stability experimental
 * @category EPUB
 * @since 0.2.0
 */
export const epubToPdf: {
  (options: PdfOptions): (book: Epub.Book) => Pdf.Document
  (book: Epub.Book, options?: PdfOptions): Pdf.Document
} = dual(
  (args) => Predicate.isTagged(args[0], "Book"),
  (book: Epub.Book, options?: PdfOptions): Pdf.Document => writePdf(readEpub(book), options)
)

// -- OpenDocument bridges ---------------------------------------------------

/**
 * Converts a Markdown document into an OpenDocument Text (`Odt.Document`).
 *
 * **Details**
 *
 * Lossy conversion: maps headings, paragraphs, nested lists, header tables,
 * and metadata to ODF text blocks; inline formatting and code languages
 * flatten to plain text.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.1.0
 */
export const markdownToOdt = (doc: Markdown.Document): Odt.Document => doc.pipe(readMarkdown, writeOdt)

/**
 * Converts an OpenDocument Text (`Odt.Document`) into a Markdown document.
 *
 * **Details**
 *
 * Lossy conversion: extracts headings, paragraphs, lists, and tables while
 * dropping ODF styles, page setup, headers/footers, and inline formatting.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.1.0
 */
export const odtToMarkdown = (doc: Odt.Document): Markdown.Document => doc.pipe(readOdt, writeMarkdown)

/**
 * Converts an OpenDocument Text (`Odt.Document`) into escaped semantic HTML.
 *
 * **Details**
 *
 * Lossy conversion: extracts headings, paragraphs, lists, and tables into bare
 * HTML tags by default, or styled/standalone HTML via `options`.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.1.0
 */
export const odtToHtml: {
  (options: HtmlOptions): (doc: Odt.Document) => string
  (doc: Odt.Document, options?: HtmlOptions): string
} = dual(
  (args) => Predicate.isTagged(args[0], "OdtDocument"),
  (doc: Odt.Document, options?: HtmlOptions): string => writeHtml(readOdt(doc), options)
)

/**
 * Converts an OpenDocument Text (`Odt.Document`) into a paginated `Pdf.Document`.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.2.0
 */
export const odtToPdf: {
  (options: PdfOptions): (doc: Odt.Document) => Pdf.Document
  (doc: Odt.Document, options?: PdfOptions): Pdf.Document
} = dual(
  (args) => Predicate.isTagged(args[0], "OdtDocument"),
  (doc: Odt.Document, options?: PdfOptions): Pdf.Document => writePdf(readOdt(doc), options)
)

/**
 * Extracts slide titles, content, and speaker notes from an OpenDocument
 * Presentation (`Odp.Presentation`) into a Markdown document.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.2.0
 */
export const odpToMarkdown = (deck: Odp.Presentation): Markdown.Document => deck.pipe(readOdp, writeMarkdown)

/**
 * Extracts slide titles, content, and speaker notes from an OpenDocument
 * Presentation (`Odp.Presentation`) into escaped semantic HTML.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.2.0
 */
export const odpToHtml: {
  (options: HtmlOptions): (deck: Odp.Presentation) => string
  (deck: Odp.Presentation, options?: HtmlOptions): string
} = dual(
  (args) => Predicate.isTagged(args[0], "OdpPresentation"),
  (deck: Odp.Presentation, options?: HtmlOptions): string => writeHtml(readOdp(deck), options)
)

/**
 * Converts one worksheet of an OpenDocument Spreadsheet (`Ods.Workbook`) into
 * a Markdown table document.
 *
 * **Details**
 *
 * Lossy conversion: exports cell values using the first row as headers and
 * right-aligning numeric columns. Drops formulas and styling.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.1.0
 */
export const odsSheetToMarkdown: {
  (sheet: string): (workbook: Ods.Workbook) => Markdown.Document
  (workbook: Ods.Workbook, sheet: string): Markdown.Document
} = dual(
  2,
  (workbook: Ods.Workbook, sheet: string): Markdown.Document => writeMarkdown(readOdsSheet(workbook, sheet))
)

/**
 * Converts one worksheet of an OpenDocument Spreadsheet (`Ods.Workbook`) into
 * an escaped semantic HTML table.
 *
 * **Details**
 *
 * Lossy conversion: exports cell values using the first row as `<th>` headers
 * and right-aligning numeric columns. Drops formulas and styling.
 *
 * @stability experimental
 * @category OpenDocument
 * @since 0.1.0
 */
export const odsSheetToHtml: {
  (sheet: string, options?: HtmlOptions): (workbook: Ods.Workbook) => string
  (workbook: Ods.Workbook, sheet: string, options?: HtmlOptions): string
} = dual(
  (args) => typeof args[0] !== "string",
  (workbook: Ods.Workbook, sheet: string, options?: HtmlOptions): string =>
    writeHtml(readOdsSheet(workbook, sheet), options)
)

// -- From CSV ---------------------------------------------------------------

/**
 * Converts CSV (or TSV) text parsed with `effect/encoding/Csv` into a Markdown
 * table document.
 *
 * **Details**
 *
 * Uses the first row as GFM table headers and right-aligns numeric columns.
 *
 * @stability experimental
 * @category CSV
 * @since 0.1.0
 */
export const csvToMarkdown: {
  (options: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }): (
    csv: string
  ) => Effect.Effect<Markdown.Document, Csv.CsvError | OfficeError>
  (
    csv: string,
    options?: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }
  ): Effect.Effect<Markdown.Document, Csv.CsvError | OfficeError>
} = dual(
  (args) => typeof args[0] === "string",
  (
    csv: string,
    options?: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }
  ): Effect.Effect<Markdown.Document, Csv.CsvError | OfficeError> => Effect.map(readCsv(csv, options), writeMarkdown)
)

/**
 * Converts CSV (or TSV) text parsed with `effect/encoding/Csv` into an escaped
 * semantic HTML table.
 *
 * **Details**
 *
 * Uses the first row as `<th>` headers and right-aligns numeric columns. Pass
 * `styled` or `standalone` via `options` for styled/wrapped HTML output.
 *
 * @stability experimental
 * @category CSV
 * @since 0.1.0
 */
export const csvToHtml: {
  (
    options: HtmlOptions & {
      readonly delimiter?: string | undefined
      readonly ignoreEmptyLines?: boolean | undefined
    }
  ): (csv: string) => Effect.Effect<string, Csv.CsvError | OfficeError>
  (
    csv: string,
    options?: HtmlOptions & {
      readonly delimiter?: string | undefined
      readonly ignoreEmptyLines?: boolean | undefined
    }
  ): Effect.Effect<string, Csv.CsvError | OfficeError>
} = dual(
  (args) => typeof args[0] === "string",
  (
    csv: string,
    options?: HtmlOptions & {
      readonly delimiter?: string | undefined
      readonly ignoreEmptyLines?: boolean | undefined
    }
  ): Effect.Effect<string, Csv.CsvError | OfficeError> =>
    Effect.map(
      readCsv(csv, { delimiter: options?.delimiter, ignoreEmptyLines: options?.ignoreEmptyLines }),
      (ir) => writeHtml(ir, options)
    )
)

// -- Unified Semantic Document IR (O(N) adapters) ---------------------------

/**
 * Input format identifiers accepted by {@link decodeDocument} and
 * {@link convert}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export type DocumentInputFormat =
  | "docx"
  | "dotx"
  | "docm"
  | "odt"
  | "epub"
  | "pptx"
  | "potx"
  | "pptm"
  | "odp"
  | "xlsx"
  | "xltx"
  | "xlsm"
  | "ods"
  | "pdf"
  | "html"
  | "markdown"
  | "eml"

/**
 * Output format identifiers accepted by {@link encodeDocument} and
 * {@link convert}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export type DocumentOutputFormat =
  | "docx"
  | "odt"
  | "epub"
  | "pdf"
  | "html"
  | "markdown"

/**
 * Options for decoding raw bytes into a semantic {@link Document.Document} via
 * {@link decodeDocument}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export interface DecodeDocumentOptions {
  /** Explicit input format override; skips auto-detection when provided. */
  readonly format?: DocumentInputFormat | undefined
  /** Optional filename hint used only when raw byte signatures are ambiguous. */
  readonly filename?: string | undefined
  /** Optional MIME type hint used only when raw byte signatures are ambiguous. */
  readonly mimeType?: string | undefined
  /** Optional worksheet name when converting `.xlsx` or `.ods` inputs. */
  readonly sheet?: string | undefined
  /** Optional password when decoding encrypted `.pdf` inputs. */
  readonly password?: string | undefined
}

/**
 * Options for encoding a semantic {@link Document.Document} to bytes via
 * {@link encodeDocument}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export interface EncodeDocumentOptions {
  readonly html?: HtmlOptions | undefined
  readonly epub?: EpubOptions | undefined
  readonly pdf?: PdfOptions | undefined
}

/**
 * Combined options for end-to-end byte conversion via {@link convert}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export interface ConvertOptions extends DecodeDocumentOptions, EncodeDocumentOptions {}

/**
 * Any decoded in-memory document value accepted synchronously by
 * {@link toDocument}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export type ConvertibleDocument =
  | Document.Document
  | Docx.Document
  | Markdown.Document
  | Epub.Book
  | Odt.Document
  | Pptx.Presentation
  | Odp.Presentation
  | Eml.Email

const tryOfficeSync = <A>(thunk: () => A): Effect.Effect<A, OfficeError> =>
  Effect.try({
    try: thunk,
    catch: (cause) =>
      Schema.is(OfficeError)(cause)
        ? cause
        : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
  })

/**
 * Converts a Word (`Docx.Document`) into a semantic {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const docxToDocument = (doc: Docx.Document): Document.Document => readDocx(doc)

/**
 * Converts a Markdown document into a semantic {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const markdownToDocument = (doc: Markdown.Document): Document.Document => readMarkdown(doc)

/**
 * Converts semantic HTML into a {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const htmlToDocument = (html: string): Document.Document => readHtml(html)

/**
 * Converts an EPUB (`Epub.Book`) into a semantic {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const epubToDocument = (book: Epub.Book): Document.Document => readEpub(book)

/**
 * Converts an OpenDocument Text (`Odt.Document`) into a semantic
 * {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const odtToDocument = (doc: Odt.Document): Document.Document => readOdt(doc)

/**
 * Converts a PowerPoint presentation into a semantic {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const pptxToDocument = (presentation: Pptx.Presentation): Document.Document => readPptx(presentation)

/**
 * Converts an OpenDocument Presentation into a semantic
 * {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const odpToDocument = (deck: Odp.Presentation): Document.Document => readOdp(deck)

/**
 * Converts an email (`Eml.Email`) into a semantic {@link Document.Document},
 * preferring its HTML body (resolving `cid:` inline assets) or falling back to
 * its plain-text body.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const emlToDocument = (email: Eml.Email): Document.Document => {
  const subj = Eml.subject(email)
  const sender = Eml.from(email)
  const meta: Document.Metadata | undefined = subj !== undefined || sender !== undefined
    ? {
      ...(subj === undefined ? {} : { title: subj }),
      ...(sender === undefined ? {} : { author: sender })
    }
    : undefined

  const htmlBody = Eml.html(email)
  let bodyBlocks: ReadonlyArray<Document.Block> = []
  if (htmlBody !== undefined && Str.isNonEmpty(Str.trim(htmlBody))) {
    let parsed = readHtml(htmlBody)
    const assets = Eml.inlineAssets(email)
    if (assets.length > 0) {
      const byCid = new Map<string, Eml.InlineAsset>()
      for (const asset of assets) {
        const cleanCid = Str.toLowerCase(Str.replace(/^<|>$/g, "")(Str.trim(asset.cid)))
        byCid.set(cleanCid, asset)
      }
      parsed = Document.mapInlines(parsed, (node) => {
        if (node._tag !== "Image" || node.bytes !== undefined) return node
        if (!/^cid:/i.test(node.url)) return node
        const rawCid = Str.slice(4)(node.url)
        let decodedCid = rawCid
        try {
          decodedCid = decodeURIComponent(rawCid)
        } catch {
          decodedCid = rawCid
        }
        const key = Str.toLowerCase(Str.replace(/^<|>$/g, "")(Str.trim(decodedCid)))
        const asset = byCid.get(key)
        if (asset === undefined) return node
        const inspected = tryInspectImage(asset.bytes)
        return { ...node, bytes: asset.bytes, mimeType: inspected?.contentType ?? asset.contentType }
      })
    }
    bodyBlocks = parsed.blocks
  } else {
    const textBody = Eml.text(email)
    if (textBody !== undefined && Str.isNonEmpty(Str.trim(textBody))) {
      bodyBlocks = Arr.filterMap(
        Str.split(/\r?\n\s*\r?\n/)(textBody),
        (chunk) => {
          const lines = Arr.filter(Arr.map(Str.split(/\r?\n/)(chunk), Str.trimEnd), Str.isNonEmpty)
          if (lines.length === 0) return Result.failVoid
          const inlines: Array<Document.Inline> = []
          for (let i = 0; i < lines.length; i++) {
            if (i > 0) inlines.push(Document.hardBreak)
            inlines.push(Document.text(lines[i]!))
          }
          return Result.succeed<Document.Block>({ _tag: "Paragraph", children: inlines })
        }
      )
    }
  }

  const first = bodyBlocks[0]
  const hasMatchingTitleHeading = subj !== undefined &&
    first !== undefined &&
    first._tag === "Heading" &&
    Str.trim(Document.inlinesText(first.children)) === Str.trim(subj)
  const blocks = subj !== undefined && Str.isNonEmpty(Str.trim(subj)) && !hasMatchingTitleHeading
    ? [Document.heading(1, subj), ...bodyBlocks]
    : bodyBlocks
  return Document.make(blocks, meta)
}

/**
 * Extracts text pages and metadata from a `Pdf.Document` into a semantic
 * {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const pdfToDocument = (doc: Pdf.Document): Effect.Effect<Document.Document, OfficeError> =>
  doc.pipe(
    Pdf.extractText,
    Effect.map((pages) => {
      const meta = Pdf.metadata(doc)
      const docMeta: Document.Metadata | undefined = meta.title !== undefined || meta.author !== undefined ||
          meta.subject !== undefined
        ? {
          ...(meta.title === undefined ? {} : { title: meta.title }),
          ...(meta.author === undefined ? {} : { author: meta.author }),
          ...(meta.subject === undefined ? {} : { subject: meta.subject })
        }
        : undefined
      const blocks: Array<Document.Block> = []
      for (const pageText of pages) {
        const paras = Arr.filter(Arr.map(Str.split(/\r?\n\s*\r?\n/)(pageText), Str.trim), Str.isNonEmpty)
        if (paras.length === 0) continue
        if (blocks.length > 0) blocks.push(Document.rule)
        for (const para of paras) blocks.push(Document.paragraph(para))
      }
      return Document.make(blocks, docMeta)
    })
  )

/**
 * Converts one worksheet of an Excel workbook into a semantic
 * {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const xlsxSheetToDocument: {
  (sheet: string): (workbook: Xlsx.Workbook) => Document.Document
  (workbook: Xlsx.Workbook, sheet: string): Document.Document
} = dual(2, (workbook: Xlsx.Workbook, sheet: string): Document.Document => readXlsxSheet(workbook, sheet))

/**
 * Converts one worksheet of an OpenDocument Spreadsheet into a semantic
 * {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const odsSheetToDocument: {
  (sheet: string): (workbook: Ods.Workbook) => Document.Document
  (workbook: Ods.Workbook, sheet: string): Document.Document
} = dual(2, (workbook: Ods.Workbook, sheet: string): Document.Document => readOdsSheet(workbook, sheet))

/**
 * Converts CSV (or TSV) text into a semantic {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const csvToDocument: {
  (options: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }): (
    csv: string
  ) => Effect.Effect<Document.Document, Csv.CsvError | OfficeError>
  (
    csv: string,
    options?: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }
  ): Effect.Effect<Document.Document, Csv.CsvError | OfficeError>
} = dual(
  (args) => typeof args[0] === "string",
  (
    csv: string,
    options?: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }
  ): Effect.Effect<Document.Document, Csv.CsvError | OfficeError> => readCsv(csv, options)
)

/**
 * Synchronously converts any decoded prose, presentation, book, or email value
 * into a semantic {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const toDocument = (input: ConvertibleDocument): Document.Document => {
  switch (input._tag) {
    case "SemanticDocument":
      return input
    case "Document":
      if (!("package" in input)) {
        throw OfficeError.make({
          reason: Unsupported.make({ message: "Use Convert.pdfToDocument(pdf) to convert a Pdf.Document" })
        })
      }
      return readDocx(input)
    case "Markdown":
      return readMarkdown(input)
    case "Book":
      return readEpub(input)
    case "OdtDocument":
      return readOdt(input)
    case "Presentation":
      return readPptx(input)
    case "OdpPresentation":
      return readOdp(input)
    case "Email":
      return emlToDocument(input)
  }
}

/**
 * Converts a semantic {@link Document.Document} into a Word (`Docx.Document`).
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const documentToDocx = (doc: Document.Document): Docx.Document => writeDocx(doc)

/**
 * Appends a semantic {@link Document.Document} onto an existing Word document
 * or template, reusing its styles and page setup.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const appendDocumentToDocx: {
  (doc: Document.Document): (target: Docx.Document) => Docx.Document
  (target: Docx.Document, doc: Document.Document): Docx.Document
} = dual(2, (target: Docx.Document, doc: Document.Document): Docx.Document => appendDocx(target, doc))

/**
 * Converts a semantic {@link Document.Document} into a `Markdown.Document`.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const documentToMarkdown = (doc: Document.Document): Markdown.Document => writeMarkdown(doc)

/**
 * Converts a semantic {@link Document.Document} into escaped semantic HTML.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const documentToHtml: {
  (options: HtmlOptions): (doc: Document.Document) => string
  (doc: Document.Document, options?: HtmlOptions): string
} = dual(
  (args) => Document.isDocument(args[0]),
  (doc: Document.Document, options?: HtmlOptions): string => writeHtml(doc, options)
)

/**
 * Converts a semantic {@link Document.Document} into a paginated `Pdf.Document`.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const documentToPdf: {
  (options: PdfOptions): (doc: Document.Document) => Pdf.Document
  (doc: Document.Document, options?: PdfOptions): Pdf.Document
} = dual(
  (args) => Document.isDocument(args[0]),
  (doc: Document.Document, options?: PdfOptions): Pdf.Document => writePdf(doc, options)
)

/**
 * Converts a semantic {@link Document.Document} into an EPUB 3 `Epub.Book`.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const documentToEpub: {
  (options: EpubOptions): (doc: Document.Document) => Epub.Book
  (doc: Document.Document, options?: EpubOptions): Epub.Book
} = dual(
  (args) => Document.isDocument(args[0]),
  (doc: Document.Document, options?: EpubOptions): Epub.Book => writeEpub(doc, options)
)

/**
 * Converts a semantic {@link Document.Document} into an OpenDocument Text
 * (`Odt.Document`).
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const documentToOdt = (doc: Document.Document): Odt.Document => writeOdt(doc)

const workbookMetadata = (
  core: {
    readonly title?: string | undefined
    readonly author?: string | undefined
    readonly subject?: string | undefined
    readonly description?: string | undefined
  }
): Document.Metadata | undefined =>
  core.title !== undefined || core.author !== undefined || core.subject !== undefined || core.description !== undefined
    ? {
      ...(core.title === undefined ? {} : { title: core.title }),
      ...(core.author === undefined ? {} : { author: core.author }),
      ...(core.subject === undefined ? {} : { subject: core.subject }),
      ...(core.description === undefined ? {} : { description: core.description })
    }
    : undefined

const xlsxWorksheetNames = (wb: Xlsx.Workbook): ReadonlyArray<string> => {
  const mainXml = Opc.getXml(wb.package, wb.main)
  if (mainXml === undefined) return []
  const sheetsEl = child(mainXml, "sheets")
  if (sheetsEl === undefined) return []
  const relsById = new Map(Arr.map(Opc.relationships(wb.package, wb.main), (r) => [r.id, r] as const))
  return Arr.filterMap(childrenNamed(sheetsEl, "sheet"), (sheetEl) => {
    const name = sheetEl.attributes.name
    if (name === undefined) return Result.failVoid
    const rid = Arr.filter(Record.toEntries(sheetEl.attributes), ([k]) => Str.endsWith(":id")(k))[0]?.[1]
    if (rid === undefined) return Result.failVoid
    const rel = relsById.get(rid)
    if (rel === undefined || rel.type !== "worksheet" || Opc.getXml(wb.package, rel.path) === undefined) {
      return Result.failVoid
    }
    return Result.succeed(name)
  })
}

const readAllWorkbookSheets = (
  names: ReadonlyArray<string>,
  readOne: (name: string) => Document.Document,
  meta?: Document.Metadata
): Document.Document => {
  if (names.length === 0) return Document.make([], meta)
  if (names.length === 1) {
    const single = readOne(names[0]!)
    return meta === undefined ? single : Document.setMetadata(single, meta)
  }
  const blocks: Array<Document.Block> = []
  for (const name of names) {
    const sheetDoc = readOne(name)
    if (sheetDoc.blocks.length === 0) continue
    if (blocks.length > 0) blocks.push(Document.rule)
    blocks.push(Document.heading(2, name))
    for (const b of sheetDoc.blocks) blocks.push(b)
  }
  return Document.make(blocks, meta)
}

/**
 * Auto-detects (or uses `options.format`) and decodes raw bytes into a
 * semantic {@link Document.Document}.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const decodeDocument = (
  bytes: Uint8Array,
  options?: DecodeDocumentOptions
): Effect.Effect<Document.Document, OfficeError> =>
  Effect.gen(function*() {
    const format: Detect.FormatId = options?.format !== undefined
      ? options.format
      : yield* Effect.flatMap(
        Detect.detect(bytes, { filename: options?.filename, mimeType: options?.mimeType }),
        Option.match({
          onNone: () =>
            Effect.fail(
              OfficeError.make({
                reason: Unsupported.make({
                  message: "Could not detect document format; pass options.format, filename, or mimeType"
                })
              })
            ),
          onSome: (found) => Effect.succeed(found.format)
        })
      )

    switch (format) {
      case "docx":
      case "dotx":
      case "docm": {
        const doc = yield* Docx.decode(bytes)
        return yield* tryOfficeSync(() => readDocx(doc))
      }
      case "odt": {
        const doc = yield* Odt.decode(bytes)
        return yield* tryOfficeSync(() => readOdt(doc))
      }
      case "epub": {
        const book = yield* Epub.decode(bytes)
        return yield* tryOfficeSync(() => readEpub(book))
      }
      case "pptx":
      case "potx":
      case "pptm": {
        const deck = yield* Pptx.decode(bytes)
        return yield* tryOfficeSync(() => readPptx(deck))
      }
      case "odp": {
        const deck = yield* Odp.decode(bytes)
        return yield* tryOfficeSync(() => readOdp(deck))
      }
      case "xlsx":
      case "xltx":
      case "xlsm": {
        const wb = yield* Xlsx.decode(bytes)
        return yield* tryOfficeSync(() => {
          const meta = wb.pipe(Xlsx.metadata, workbookMetadata)
          const budget = makeTabularBudget()
          if (options?.sheet !== undefined) {
            const single = readXlsxSheet(wb, options.sheet, budget)
            return meta === undefined ? single : Document.setMetadata(single, meta)
          }
          return readAllWorkbookSheets(
            xlsxWorksheetNames(wb),
            (name) => readXlsxSheet(wb, name, budget),
            meta
          )
        })
      }
      case "ods": {
        const wb = yield* Ods.decode(bytes)
        return yield* tryOfficeSync(() => {
          const meta = wb.pipe(Ods.metadata, workbookMetadata)
          const budget = makeTabularBudget()
          if (options?.sheet !== undefined) {
            const single = readOdsSheet(wb, options.sheet, budget)
            return meta === undefined ? single : Document.setMetadata(single, meta)
          }
          return readAllWorkbookSheets(
            Ods.sheetNames(wb),
            (name) => readOdsSheet(wb, name, budget),
            meta
          )
        })
      }
      case "pdf": {
        const pdf = yield* Pdf.decode(
          bytes,
          options?.password === undefined ? undefined : { password: options.password }
        )
        return yield* pdfToDocument(pdf)
      }
      case "eml": {
        const email = yield* Eml.decode(bytes)
        return yield* tryOfficeSync(() => emlToDocument(email))
      }
      case "html":
        return yield* tryOfficeSync(() => readHtml(decodeText(bytes)))
      case "markdown":
        return yield* tryOfficeSync(() => {
          const md = Markdown.decodeString(decodeText(bytes))
          if (depthExceededDocs.has(md)) {
            throw OfficeError.make({
              reason: Unsupported.make({ message: "Markdown blockquote nesting exceeds maximum depth (128)" })
            })
          }
          return readMarkdown(md)
        })
      default:
        return yield* OfficeError.make({
          reason: Unsupported.make({ message: `Format "${format}" cannot be decoded into a semantic Document` })
        })
    }
  })

/**
 * Encodes a semantic {@link Document.Document} directly into target format
 * bytes (`docx`, `odt`, `epub`, `pdf`, `html`, or `markdown`).
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const encodeDocument: {
  (format: DocumentOutputFormat, options?: EncodeDocumentOptions): (
    doc: Document.Document
  ) => Effect.Effect<Uint8Array, OfficeError>
  (
    doc: Document.Document,
    format: DocumentOutputFormat,
    options?: EncodeDocumentOptions
  ): Effect.Effect<Uint8Array, OfficeError>
} = dual(
  (args) => Document.isDocument(args[0]),
  (
    doc: Document.Document,
    format: DocumentOutputFormat,
    options?: EncodeDocumentOptions
  ): Effect.Effect<Uint8Array, OfficeError> => {
    switch (format) {
      case "docx":
        return Effect.flatMap(tryOfficeSync(() => writeDocx(doc)), Docx.encode)
      case "odt":
        return Effect.flatMap(tryOfficeSync(() => writeOdt(doc)), Odt.encode)
      case "epub":
        return Effect.flatMap(tryOfficeSync(() => writeEpub(doc, options?.epub)), Epub.encode)
      case "pdf":
        return Effect.flatMap(tryOfficeSync(() => writePdf(doc, options?.pdf)), Pdf.encode)
      case "html":
        return tryOfficeSync(() => utf8Encode(writeHtml(doc, options?.html)))
      case "markdown":
        return Effect.flatMap(tryOfficeSync(() => writeMarkdown(doc)), Markdown.encode)
    }
  }
)

/**
 * Auto-detects the input format of raw bytes, decodes it through the semantic
 * {@link Document.Document} IR, and encodes it into `to`.
 *
 * @stability experimental
 * @category Document IR
 * @since 0.3.0
 */
export const convert: {
  (to: DocumentOutputFormat, options?: ConvertOptions): (
    bytes: Uint8Array
  ) => Effect.Effect<Uint8Array, OfficeError>
  (
    bytes: Uint8Array,
    to: DocumentOutputFormat,
    options?: ConvertOptions
  ): Effect.Effect<Uint8Array, OfficeError>
} = dual(
  (args) => typeof args[0] !== "string",
  (
    bytes: Uint8Array,
    to: DocumentOutputFormat,
    options?: ConvertOptions
  ): Effect.Effect<Uint8Array, OfficeError> =>
    Effect.flatMap(decodeDocument(bytes, options), (doc) => encodeDocument(doc, to, options))
)
