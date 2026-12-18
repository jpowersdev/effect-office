/**
 * Cross-format document conversions across Markdown, HTML, Word (`.docx`), and
 * PDF.
 *
 * Conversions pass through an internal semantic document representation
 * (headings, paragraphs, bold, italic, strikethrough, inline code, links,
 * images, code blocks, blockquotes, lists, tables, and rules). Unlike native
 * format edits (`Docx.flatMap`, `Pdf.flatMap`, etc.), cross-format conversion
 * is inherently lossy: format-specific layout, custom styles, headers/footers,
 * comments, and arbitrary HTML wrappers/CSS are not preserved.
 *
 * @stability experimental
 * @since 0.1.0
 */
import type * as Docx from "./Docx.ts"
import { readDocx, writeDocx } from "./internal/docxIr.ts"
import { readHtml, writeHtml } from "./internal/html.ts"
import { readMarkdown, writeMarkdown } from "./internal/markdownIr.ts"
import { writePdf } from "./internal/pdfIr.ts"
import type * as Markdown from "./Markdown.ts"
import type * as Pdf from "./Pdf.ts"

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
 * Converts a Markdown document into a paginated `Pdf.Document`.
 *
 * **Details**
 *
 * Lossy conversion: maps semantic blocks onto auto-paginated PDF layout
 * primitives using standard built-in fonts (`WinAnsiEncoding`). Inline link
 * targets and mixed inline styles within a single paragraph flatten to plain
 * text, and URL-only images render as alt text.
 *
 * @stability experimental
 * @category Markdown
 * @since 0.1.0
 */
export const markdownToPdf = (doc: Markdown.Document): Pdf.Document => doc.pipe(readMarkdown, writePdf)

/**
 * Converts a Markdown document into an escaped semantic HTML fragment.
 *
 * **Details**
 *
 * Emits bare semantic tags (`<h1>`–`<h6>`, `<p>`, `<ul>`/`<ol>`, `<blockquote>`,
 * `<pre><code>`, `<table>`, `<hr>`, `<strong>`, `<em>`, `<code>`, `<a>`, `<img>`)
 * without wrapper `<html>`/`<body>` tags or inline styles.
 *
 * @stability experimental
 * @category Markdown
 * @since 0.1.0
 */
export const markdownToHtml = (doc: Markdown.Document): string => doc.pipe(readMarkdown, writeHtml)

// -- From Docx --------------------------------------------------------------

/**
 * Converts a Word (`Docx.Document`) into a Markdown document.
 *
 * **Details**
 *
 * Lossy conversion: preserves document structure (headings, paragraphs, bold,
 * italic, inline code, hyperlinks, lists, blockquotes, code blocks, tables,
 * horizontal rules, and image references). Drops page layout, margins, custom
 * styles, colors, headers/footers, comments, bookmarks, strikethrough, and
 * nested list hierarchy (flattened into Markdown list items).
 *
 * @stability experimental
 * @category Docx
 * @since 0.1.0
 */
export const docxToMarkdown = (doc: Docx.Document): Markdown.Document => doc.pipe(readDocx, writeMarkdown)

/**
 * Converts a Word (`Docx.Document`) into an escaped semantic HTML fragment.
 *
 * **Details**
 *
 * Lossy conversion: extracts semantic document structure (including nested
 * lists, strikethrough, and hyperlinks) into bare HTML tags. Drops Word page
 * setup, custom styles, colors, headers/footers, comments, and tracked
 * deletions. Embedded image references emit `<img src="word/media/...">`.
 *
 * @stability experimental
 * @category Docx
 * @since 0.1.0
 */
export const docxToHtml = (doc: Docx.Document): string => doc.pipe(readDocx, writeHtml)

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
 * `blockquote`, `ul`/`ol`/`li`, `table`, `hr`, `strong`/`b`, `em`/`i`, `code`,
 * `a`, `img`, `br`) and strips `<head>`, `<script>`, `<style>`, CSS, classes,
 * layout containers (`div`/`section`), and `colspan`/`rowspan`. Nested lists
 * and strikethrough flatten to canonical Markdown.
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
