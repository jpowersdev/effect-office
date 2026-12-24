# Produced fixtures

`../produced` holds files written by other libraries and applications, each with the output
`test/Produced.test.ts` expects from it. They test reading files this library did not write.
Every file holds the same synthetic content (`content.cjs`, `document.md`, `document.html`):
a timecard with names, rates, dates, formulas, merged cells, links and comments, using accents,
typographic quotes, the euro sign, ligatures and a little Japanese. None of it is real data.
Don't add files copied from real documents; recreate their structure here instead.

## Producers

| Folder | File                 | Producer                                                       |
| ------ | -------------------- | -------------------------------------------------------------- |
| pdf    | pdfkit-standard      | pdfkit 0.21.0, standard 14 fonts (`pdf.cjs`)                   |
| pdf    | pdfkit-embedded      | pdfkit 0.21.0, embedded Noto Sans (`pdf.cjs`)                  |
| pdf    | react-pdf            | @react-pdf/renderer 4.9.2 (`pdf.cjs`)                          |
| pdf    | pdf-lib              | pdf-lib 1.17.1, rotated text (`pdf.cjs`)                       |
| pdf    | pdf-lib-xobject      | pdf-lib 1.17.1, pages embedded as form XObjects (`pdf.cjs`)    |
| pdf    | reportlab-standard   | ReportLab 5.2.0, ASCII85 streams (`pdf_reportlab.py`)          |
| pdf    | reportlab-ttf        | ReportLab 5.2.0, embedded Noto Sans (`pdf_reportlab.py`)       |
| pdf    | typst                | Typst 0.15.1, bundled fonts (`typst.typ`)                      |
| pdf    | chrome               | Chrome 159 headless print, Noto Sans and Noto Sans JP          |
| pdf    | quartz               | macOS Quartz and Core Text, MacRoman fonts (`quartz.swift`)    |
| pdf    | latex                | pdfTeX 1.40.27 (`latex.tex`)                                   |
| pdf    | latex-glyphnames     | pdfTeX without ToUnicode maps: only glyph names identify text  |
| pdf    | ghostscript          | Ghostscript 10.07.1 pdfwrite, re-encoded Helvetica             |
| pdf    | libreoffice          | LibreOffice 26.2 Writer, from `document.html`                  |
| pdf    | *-right-to-left      | Chrome, Typst, Quartz and LibreOffice: Hebrew, Arabic, Persian |
| fonts  | boxes, boxes-\*      | fontTools 4, made-up letters (`fonts.py`)                      |
| fonts  | color-\*             | fontTools 4, made-up color glyphs (`color_fonts.py`)           |
| xlsx   | exceljs, sheetjs     | exceljs 4.4.0, SheetJS 0.18.5 (`xlsx.cjs`)                     |
| xlsx   | openpyxl, xlsxwriter | openpyxl 3.1.5, XlsxWriter 3.3.7 (`xlsx.py`)                   |
| xlsx   | poi, poi-streaming   | Apache POI 5.4.1 XSSF and SXSSF (`Poi.java`)                   |
| xlsx   | openxml-sdk          | Open XML SDK 3.3.0, prefixed `x:` elements (`openxml/`)        |
| xlsx   | libreoffice          | LibreOffice 26.2 Calc, from `openpyxl.xlsx`                    |
| docx   | python-docx          | python-docx 1.2.0 (`office.py`)                                |
| docx   | docx-js              | docx 9.19.0 (`office.cjs`)                                     |
| docx   | poi                  | Apache POI 5.4.1 XWPF (`Poi.java`)                             |
| docx   | openxml-sdk          | Open XML SDK 3.3.0 (`openxml/`)                                |
| docx   | pandoc               | pandoc 3.11, from `document.md`                                |
| docx   | textutil             | macOS textutil, from `document.html`                           |
| docx   | libreoffice          | LibreOffice 26.2 Writer, from `document.html`                  |
| pptx   | python-pptx          | python-pptx 1.0.2 (`office.py`)                                |
| pptx   | pptxgenjs            | pptxgenjs 4.0.1, with a chart (`office.cjs`)                   |
| pptx   | poi                  | Apache POI 5.4.1 XSLF (`Poi.java`)                             |
| pptx   | pandoc               | pandoc 3.11, from `document.md`                                |
| pptx   | libreoffice          | LibreOffice 26.2 Impress, from `python-pptx.pptx`              |
| odf    | libreoffice.odt      | LibreOffice 26.2 Writer, from `document.html`                  |
| odf    | pandoc.odt           | pandoc 3.11, from `document.md`                                |
| odf    | libreoffice-calc     | LibreOffice 26.2 Calc, from `openpyxl.xlsx`                    |
| odf    | libreoffice-impress  | LibreOffice 26.2 Impress, from `python-pptx.pptx`              |

## Expected output

Another reader writes most of the expected output:

- XLSX: openpyxl (`expected_xlsx.py`), as `{ sheets: [{ name, cells, merged, hyperlinks, comments }] }`.
- DOCX: mammoth's HTML, with `<br />` as a line break and footnotes left out (`expected_docx.cjs`).
- PPTX and ODP: python-pptx and odfpy, as slide text and notes (`expected_office.py`).
- ODS: pandas with odfpy (`expected_office.py`). Dates and times are compared by position only,
  because `Ods` returns them as the text the sheet shows.
- Fonts: HarfBuzz (`fonts.py`), as the glyphs of each text in `shaped.json` with where they are
  drawn. `test/Font.test.ts` reads these.
- Color fonts: HarfBuzz (`color_fonts.py`), as the colors at points of each glyph in `colored.json`.
  `test/FontColors.test.ts` reads these.
- `../harfbuzz`: HarfBuzz itself, as its own tests expect it (see below). `test/Shaping.test.ts` reads these.

The PDF and ODT expected text is checked by hand, and `produce.sh` leaves it alone. It started
from `pdftotext -raw` (poppler) and the LibreOffice text export, then was corrected where those
are wrong: poppler joins words it judges too close ("WeeklyTimecard"), splits rotated text into
single letters, and LibreOffice puts footnote markers in the text. Ghostscript's file reads
"−" for the hyphen because its ISOLatin1Encoding maps 0x2D to `/minus`.
Pages are separated by form feeds.

## HarfBuzz's tests

`../harfbuzz` holds the shaping tests of HarfBuzz, as harfrust carries them, with the glyphs that
harfrust gives for each: `tests.json.br` (the texts, options and glyphs) and `fonts.br` (the fonts
they need). `node harfbuzz.mjs <checkout> <shaper>` writes both from a checkout that vendors
harfrust and its `hr-shape` program. `../NOTICE.md` lists where they come from, and the few tests
left out because their fonts may not be passed on.

## Regenerating

`produce.sh <tools-dir>` rewrites every fixture and the generated expected output. It runs on
macOS (Quartz and textutil). Diff the expected output afterwards: the binaries change on every
run (timestamps, IDs), the expected output should not.

`<tools-dir>` holds:

- `node_modules`: `npm i exceljs pptxgenjs pdfkit @react-pdf/renderer react pdf-lib mammoth xlsx docx @expo-google-fonts/noto-sans @expo-google-fonts/noto-sans-jp @expo-google-fonts/noto-sans-hebrew @expo-google-fonts/noto-naskh-arabic`
- `venv`: `python3 -m venv venv && venv/bin/pip install openpyxl python-docx python-pptx reportlab xlsxwriter odfpy pandas fonttools brotli uharfbuzz pillow`
- `poi`: the Apache POI 5.4.1 jars (`poi`, `poi-ooxml`, `poi-ooxml-lite`) and their dependencies:
  `xmlbeans`, `commons-codec`, `commons-collections4`, `commons-compress`, `commons-io`,
  `commons-lang3`, `commons-math3`, `log4j-api` and `SparseBitSet`

and on `PATH`: HarfBuzz (`hb-raster`), Node, Java 21, typst, pdflatex, Ghostscript, pandoc, Swift, .NET 8 (`dotnet`) and
LibreOffice (`soffice`), plus Google Chrome in `/Applications`. `PDFLATEX`, `GS` and `SOFFICE`
override where those are found.

## Fonts

The PDFs embed subsets of Noto Sans, Noto Sans JP, Noto Sans Hebrew, Noto Naskh Arabic, Liberation Sans and Liberation Serif (SIL Open
Font License 1.1), Libertinus Serif (OFL 1.1), Latin Modern (GUST Font License) and OpenSymbol
(LibreOffice's, under its MPL/LGPL licensing). Those licenses allow embedding them in documents.
