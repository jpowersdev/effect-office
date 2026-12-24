/**
 * Create and edit Office, calendar, and contact files.
 *
 * @stability experimental
 * @since 0.1.0
 */

/**
 * Pictures made of pixels, and their PNG and JPEG files.
 *
 * @stability experimental
 * @since 0.9.0
 */
export * as Bitmap from "./Bitmap.ts"

/**
 * Charts for slides and worksheets: one model that `Pptx` and `Xlsx` both write
 * and read back.
 *
 * @stability experimental
 * @since 0.6.0
 */
export * as Chart from "./Chart.ts"

/**
 * Cross-format document conversions (Markdown, HTML, Docx, Pdf).
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Convert from "./Convert.ts"

/**
 * File format detection from raw bytes, filenames, or MIME types.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Detect from "./Detect.ts"

/**
 * Format-agnostic semantic document intermediate representation.
 *
 * @stability experimental
 * @since 0.3.0
 */
export * as Document from "./Document.ts"

/**
 * Word documents.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Docx from "./Docx.ts"

/**
 * Email messages (`.eml`).
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Eml from "./Eml.ts"

/**
 * EPUB 3 e-books (`.epub`).
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Epub from "./Epub.ts"

/**
 * Fonts: reading font files, laying out and measuring text, and text as outlines.
 *
 * @stability experimental
 * @since 0.12.0
 */
export * as Font from "./Font.ts"

/**
 * Where words divide at the end of a line, for hyphenating PDF text.
 *
 * @stability experimental
 * @since 0.8.0
 */
export * as Hyphenation from "./Hyphenation.ts"

/**
 * iCalendar files (`.ics`).
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Ical from "./Ical.ts"

/**
 * Markdown parsing, editing, and serialization.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Markdown from "./Markdown.ts"

/**
 * Streaming `.mbox` email archives built on `Eml`.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Mbox from "./Mbox.ts"

/**
 * MIME entity parser and serializer (RFC 5322 / RFC 2045 / RFC 2047).
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Mime from "./Mime.ts"

/**
 * OpenDocument Presentation (`.odp`) decks.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Odp from "./Odp.ts"

/**
 * OpenDocument Spreadsheet (`.ods`) workbooks.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Ods from "./Ods.ts"

/**
 * OpenDocument Text (`.odt`) documents.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Odt from "./Odt.ts"

/**
 * Errors shared by the formats.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as OfficeError from "./OfficeError.ts"

/**
 * The package format that the others are built on.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Opc from "./Opc.ts"

/**
 * PDF documents.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Pdf from "./Pdf.ts"

/**
 * PowerPoint presentations.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Pptx from "./Pptx.ts"

/**
 * Formatted text, shared by documents and slides.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as RichText from "./RichText.ts"

/**
 * vCard contact files (`.vcf`).
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Vcard from "./Vcard.ts"

/**
 * Excel workbooks.
 *
 * @stability experimental
 * @since 0.1.0
 */
export * as Xlsx from "./Xlsx.ts"
