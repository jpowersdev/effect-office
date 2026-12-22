# @jpowersdev/effect-office

## 0.5.1

### Patch Changes

- [#14](https://github.com/jpowersdev/effect-office/pull/14) [`aef5fda`](https://github.com/jpowersdev/effect-office/commit/aef5fda430b714df903e5948cbff1887efe68577) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Read files that other libraries and applications wrote, tested against 38 fixtures written by 22 other producers.
  
  - `Pdf.extractText` follows the text and graphics state (CTM, `Tm`/`Td`/`T*`, character, word and
    horizontal spacing, form XObjects) to place glyphs, and joins them into words and lines by
    position and font widths. Before, it dropped spaces between words in most PDFs, letter-spaced others,
    and read nothing from content streams compressed with ASCII85.
  - Text decoding supports MacRoman and Standard encodings, `/Differences` glyph names from the Adobe
    Glyph List, ToUnicode ranges that map to several characters, embedded and UCS-2 CMaps, and Type3
    fonts, and expands ligatures such as "ﬁ".
  - PDF streams decode ASCIIHex, LZW and RunLength filters and abbreviated filter names, and literal
    strings handle line continuations and bare CR line ends.
  - XLSX, DOCX and PPTX parts read whatever namespace prefix the producer bound (the Open XML SDK writes
    `<x:worksheet>`).
  - `Xlsx` reads a formula cell with an empty cached value (`<v/>`, as openpyxl writes) as no value.
  - ODF text keeps a line break between the paragraphs of a spreadsheet cell or section, and leaves footnote bodies
    out of the paragraph they are anchored in (`Odt.footnotes` reads them).

## 0.5.0

### Minor Changes

- [#12](https://github.com/jpowersdev/effect-office/pull/12) [`b5d5f23`](https://github.com/jpowersdev/effect-office/commit/b5d5f23ebac8314e158b6c283852a56d30b60a85) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add OOXML `<p:timing>` slide animation and click-to-reveal bullet support to `Pptx` and `office`:
  
  - **`Pptx.Slide` (`reveal` & `animations`)**: Add `reveal` presets (`"by-paragraph"`, `"fade-by-paragraph"`, `"fly-in-by-paragraph"`) for one-click bullet reveals across filled content text placeholders (excluding titles and chrome placeholders like footers, dates, headers, and slide numbers) and text boxes, plus structured `animations` targeting placeholders or freeform `{ shape }` indices with `"appear"` / `"fade"` / `"flyIn"` / `"wipe"` effects, `"click"` / `"withPrevious"` / `"afterPrevious"` triggers (using native PowerPoint `evt="onBegin"` mainSeq triggers and cumulative chain delays), `durationMs`, `delayMs`, `byParagraph`, and `fromParagraph`.
  - **`Pptx.animations(deck, slide)`**: Parse slide main-sequence `<p:timing>` trees (including `mc:AlternateContent`-wrapped timing) back into structured `SlideAnimationInfo` steps.
  - **`office patch` & `office inspect`**: Support `reveal` and `animations` in `addSlide` specs (with strict `effect/Schema` validation and ODP rejection) and report per-slide `animations` counts in `office inspect`.

## 0.4.0

### Minor Changes

- [#9](https://github.com/jpowersdev/effect-office/pull/9) [`e248fd6`](https://github.com/jpowersdev/effect-office/commit/e248fd69e918ea42f768ecd9fb8f657a3aaab4a6) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add multi-placeholder PowerPoint template support in `Pptx`:
  
  - Extend `Pptx.LayoutInfo` with structured `slots` (`name`, `type`, `idx`, and resolved `box` in inches with `slideMaster` `a:xfrm` inheritance).
  - Add `Slide.placeholders` to populate named, indexed (`idx`), or unique-type layout placeholders with text, `Pptx.placeholderImage` (`contain` / `cover` / `stretch`), or `Pptx.placeholderTable`.
  - Add built-in `"Section Header"`, `"Two Content"`, `"Comparison"`, and `"Picture with Caption"` layouts to `Pptx.empty`.

## 0.3.0

### Minor Changes

- [#8](https://github.com/jpowersdev/effect-office/pull/8) [`db8789b`](https://github.com/jpowersdev/effect-office/commit/db8789b81a861a0820faa3e6dc0814ff9faf4a48) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add public semantic `Document` IR module, expanded `Detect` format/extension/MIME detection, and O(N) `Convert.toDocument`, `Convert.decodeDocument`, `Convert.encodeDocument`, and `Convert.convert` pipelines.

- [#6](https://github.com/jpowersdev/effect-office/pull/6) [`4d82b50`](https://github.com/jpowersdev/effect-office/commit/4d82b50aadf69e45035d8a77caa5f5fe35896c96) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add Tier 3 essential capabilities and full streaming read/write support across `Pdf`, `Xlsx`, `Ods`, `Vcard`, and `Ical`:
  
  - **PDF AES-256 (V5 / R5–R6) decryption:** Support Standard Security Handler V5 / R5 (SHA-256) and V5 / R6 (ISO 32000-2 Algorithm 2.B) using zero-dependency Web Crypto (`crypto.subtle`), supporting both user and owner passwords, `/Perms` integrity verification, and `/StmF`/`/StrF` crypt filter resolution.
  - **XLSX `<cols>` and shared-formula shifting:** Shift and split `<cols>` column definitions on `Xlsx.insertColumns` / `Xlsx.deleteColumns`, expand shared-formula slave cells (`<f t="shared" si="..."/>`) in `Xlsx.cells` / `Xlsx.cell`, and materialize & shift shared-formula groups accurately on both edited and cross-sheet structural edits.
  - **Streaming XLSX writer & reader (`Xlsx.encodeStream`, `Xlsx.streamRows`, `Xlsx.streamRecords`):** Stream large multi-sheet `.xlsx` workbooks directly into `Stream<Uint8Array, OfficeError | E, R>` via `effect/encoding/Zip`, and stream rows or `Schema`-validated records (with cell-addressed errors) out of `.xlsx` worksheets via `Zip.decode()` + `Xml.elements()` without buffering the worksheet DOM.
  - **Streaming ODS writer & reader (`Ods.encodeStream`, `Ods.streamRows`, `Ods.streamRecords`):** Stream `.ods` archives with uncompressed `mimetype` first and single-pass O(1) streaming row/record reading from either `Uint8Array` or `Stream<Uint8Array>`.
  - **Streaming vCard & iCalendar (`Vcard` & `Ical` `decodeStream`, `encodeStream`, `decodeChannel`, `encodeChannel`):** Incrementally decode and encode arbitrarily large `.vcf` address books and `.ics` calendars across chunk boundaries with O(1) memory per contact or calendar component.

## 0.2.1

### Patch Changes

- [`cb8b35a`](https://github.com/jpowersdev/effect-office/commit/cb8b35afad25ce1cca1979aee6058611ea0d3c1b) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Use standard relative `Target` paths in OPC `.rels` relationship files instead of root-relative leading-slash targets, fixing DOCX/XLSX/PPTX compatibility with macOS Cocoa readers (`textutil`, Preview, QuickLook, Pages, and TextEdit).

## 0.2.0

### Minor Changes

- [#3](https://github.com/jpowersdev/effect-office/pull/3) [`1d7ae2b`](https://github.com/jpowersdev/effect-office/commit/1d7ae2b689afda334ab926bc6c3d7464f1659e92) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Add Tier 2 capabilities across all document, spreadsheet, presentation, PDF, OpenDocument, calendar, contact, email, Markdown, EPUB, conversion, and detection modules, plus automatic `/*#__PURE__*/` tree-shaking annotations via `babel-plugin-annotate-pure-calls` during build:
  
  - **Docx**: page setup, section breaks, different-first-page headers/footers (`firstHeader`/`firstFooter`/`setFirstHeader`/`setFirstFooter`), merged & styled table cells (`colSpan`/`rowSpan`), `tableRows`/`setTableCell`, nested multi-level lists, headings 1–6, fields (`date`/`title`/`author`/`toc`), tab stops, first-line/hanging indents, footnotes, comments, tracked changes (`inserted`/`deleted`/`acceptTrackedChanges`), floating images, and `docProps/core.xml` metadata.
  - **Xlsx**: extended cell styling (`underline`/`strike`/`font`/`vAlign`/`wrapText`), sheet rename/remove, row/column sizing & hiding, merged cells, freeze panes, auto-filters, hyperlinks, comments, data validations, conditional formatting (`cellIs`/`expression`/`colorScale`/`dataBar`), print setup, formula-aware `insertRows`/`deleteRows`/`insertColumns`/`deleteColumns`, embedded images, and core metadata.
  - **Pdf**: vector `drawing` blocks with `/ExtGState` opacity, spanning & styled table cells, clickable link annotations, `/Outlines` bookmarks read/write, `metadata` accessor, page `rotate` & `setCropBox`, lossless `stamp` overlays, AcroForm `formFields` & `fillForm` (with flattening), `extractImages`, and user-password PDF decryption (Standard V1–V4 / R2–R4, RC4-40/128 and AES-128).
  - **Pptx**: speaker notes (`notes`/`setNotes`), preset shape geometry, rotation, opacity, shape hyperlinks, slide transitions, merged & styled table cells, `layoutInfo`, and core metadata.
  - **Odt, Ods, Odp**: shared `meta.xml` metadata, `Odt` headers/footers/links/footnotes/images/nested lists/merged tables, `Ods` OpenFormula cells/styles/merges/column widths/named ranges/rename, and `Odp` shapes/images/tables/speaker notes.
  - **Ical & Vcard**: structured `RRule` parsing/formatting, RFC 5545 `expand` recurrence engine (`DAILY`/`WEEKLY`/`MONTHLY`/`YEARLY`, `BYDAY` ordinals, `BYSETPOS`, IANA `TZID` wall-clock handling, `EXDATE`/`RDATE`, `RECURRENCE-ID` overrides), unified `Ical.append` for `VEVENT`/`VTODO`/`VJOURNAL` plus `VALARM`, `attendeeDetails`/`organizer`/`tzid`, structured vCard `N`/`ADR`/`ORG`/`PHOTO`/`BDAY`/`CATEGORIES`/`GEO`/`SOCIALPROFILE`, and `normalizeVersion`.
  - **Mime, Eml, Mbox**: non-UTF-8 charset decoding (`decodeText`), RFC 2231 `filename*=` & continuations, inline `cid:` `multipart/related` assets, threading (`reply`/`inReplyTo`/`references`), S/MIME inspection (`isSigned`/`isEncrypted`), `mboxo`/`mboxrd`/`mboxcl`/`mboxcl2` modes, and byte-offset `Mbox.index`.
  - **Markdown & Epub**: Markdown footnotes, inline & display math, definition lists, GFM autolinks, reference-style links, HTML entities; EPUB hierarchical TOC (`Chapter.children`) + EPUB 2 `toc.ncx` fallback, `metadata` accessor, cover images, stylesheets, embedded fonts, and full Dublin Core metadata.
  - **Convert & Detect**: dual pipeable `*ToHtml`/`*ToEpub` options, customizable `HtmlTheme` tokens in `HtmlOptions`, `odpToMarkdown`/`odpToHtml`/`odtToPdf`/`epubToPdf`, and byte-level detection for `.rtf`, legacy OLE2 (`.doc`/`.xls`/`.ppt`), and encrypted OOXML packages.

## 0.1.1

### Patch Changes

- [`5a33949`](https://github.com/jpowersdev/effect-office/commit/5a33949164aef3091b5601ae477a4c04d360181c) Thanks [@jpowersdev](https://github.com/jpowersdev)! - Mark package as `"sideEffects": false` to enable bundler tree-shaking across modules.
