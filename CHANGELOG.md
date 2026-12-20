# @jpowersdev/effect-office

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
