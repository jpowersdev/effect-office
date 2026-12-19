/**
 * Cross-format document conversions across Markdown, HTML, Word (`.docx`),
 * PowerPoint (`.pptx`), Excel (`.xlsx`), EPUB (`.epub`), OpenDocument
 * (`.odt`, `.ods`, `.odp`), CSV, and PDF.
 *
 * Conversions pass through an internal semantic document representation
 * (headings, paragraphs, bold, italic, strikethrough, inline code, links,
 * images, code blocks, blockquotes, nested lists, tables, rules, and metadata).
 * Unlike native format edits (`Docx.flatMap`, `Pdf.flatMap`), cross-format
 * conversion is lossy: page layout, custom styles, headers/footers, comments,
 * and arbitrary CSS are not preserved.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Effect from "effect/Effect"
import type * as Csv from "effect/encoding/Csv"
import { dual } from "effect/Function"
import * as Predicate from "effect/Predicate"
import type * as Docx from "./Docx.ts"
import type * as Epub from "./Epub.ts"
import { appendDocx, readDocx, writeDocx } from "./internal/docxIr.ts"
import { readEpub, writeEpub } from "./internal/epubIr.ts"
import { type HtmlTheme as InternalHtmlTheme, readHtml, writeHtml } from "./internal/html.ts"
import { readMarkdown, writeMarkdown } from "./internal/markdownIr.ts"
import { readOdp, readOdt, writeOdt } from "./internal/odfIr.ts"
import { writePdf } from "./internal/pdfIr.ts"
import { readPptx } from "./internal/pptxIr.ts"
import { readCsv, readOdsSheet, readXlsxSheet } from "./internal/tabularIr.ts"
import type * as Markdown from "./Markdown.ts"
import type * as Odp from "./Odp.ts"
import type * as Ods from "./Ods.ts"
import type * as Odt from "./Odt.ts"
import type { OfficeError } from "./OfficeError.ts"
import type * as Pdf from "./Pdf.ts"
import type * as Pptx from "./Pptx.ts"
import type * as Xlsx from "./Xlsx.ts"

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
export const markdownToPdf = (doc: Markdown.Document): Pdf.Document => doc.pipe(readMarkdown, writePdf)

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
 * italic, strikethrough, inline code, hyperlinks, lists, blockquotes, code
 * blocks, tables, horizontal rules, and image references). Drops page layout,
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
 * inline-styled/standalone HTML when configured via `options`. Drops Word page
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
export const docxToPdf = (doc: Docx.Document): Pdf.Document => doc.pipe(readDocx, writePdf)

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
export const htmlToPdf = (html: string): Pdf.Document => writePdf(readHtml(html))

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
export const epubToPdf = (book: Epub.Book): Pdf.Document => book.pipe(readEpub, writePdf)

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
export const odtToPdf = (doc: Odt.Document): Pdf.Document => doc.pipe(readOdt, writePdf)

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
