#!/usr/bin/env bash
# Regenerates every produced fixture and its expected output. See README.md.
# Usage: produce.sh <tools-dir>
#   <tools-dir> holds node_modules, venv and poi as README.md lists, and receives scratch files.
# The PDF and ODT expected text is checked by hand (see README.md), so this script does not write it.
set -euo pipefail
here="$(cd "$(dirname "$0")" && pwd)"
tools="$(cd "$1" && pwd)"
out="$here/../produced"
fonts="$tools/fonts"
py="$tools/venv/bin/python"
export NODE_PATH="$tools/node_modules"

mkdir -p "$fonts"
cp "$tools"/node_modules/@expo-google-fonts/noto-sans/400Regular/NotoSans_400Regular.ttf "$fonts"/
cp "$tools"/node_modules/@expo-google-fonts/noto-sans/700Bold/NotoSans_700Bold.ttf "$fonts"/
cp "$tools"/node_modules/@expo-google-fonts/noto-sans-jp/400Regular/NotoSansJP_400Regular.ttf "$fonts"/
cp "$tools"/node_modules/@expo-google-fonts/noto-sans-hebrew/400Regular/NotoSansHebrew_400Regular.ttf "$fonts"/
cp "$tools"/node_modules/@expo-google-fonts/noto-naskh-arabic/400Regular/NotoNaskhArabic_400Regular.ttf "$fonts"/

cd "$here"

# PDF
node pdf.cjs "$out/pdf" "$fonts"
"$py" pdf_reportlab.py "$out/pdf" "$fonts"
typst compile --ignore-system-fonts --creation-timestamp 0 typst.typ "$out/pdf/typst.pdf"
sed "s#FONTS_DIR#file://$fonts#g" chrome.html > "$tools/chrome.html"
"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" --headless --disable-gpu --no-pdf-header-footer \
  --print-to-pdf="$out/pdf/chrome.pdf" "file://$tools/chrome.html" 2>/dev/null
# Hebrew and Arabic
typst compile --ignore-system-fonts --font-path "$fonts" --creation-timestamp 0 right-to-left.typ \
  "$out/pdf/typst-right-to-left.pdf"
sed "s#FONTS_DIR#file://$fonts#g" right-to-left.html > "$tools/right-to-left.html"
"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" --headless --disable-gpu --no-pdf-header-footer \
  --print-to-pdf="$out/pdf/chrome-right-to-left.pdf" "file://$tools/right-to-left.html" 2>/dev/null
swift right-to-left.swift "$out/pdf/quartz-right-to-left.pdf" "$fonts/NotoSansHebrew_400Regular.ttf"
# latex-glyphnames.pdf drops the ToUnicode maps, so only the glyph names in /Differences identify the text.
(
  cd "$tools"
  export SOURCE_DATE_EPOCH=0 FORCE_SOURCE_DATE=1
  "${PDFLATEX:-pdflatex}" -interaction=batchmode "$here/latex.tex" </dev/null >/dev/null
  "${PDFLATEX:-pdflatex}" -interaction=batchmode -jobname=latex-glyphnames "\\pdfgentounicode=0\\input{$here/latex.tex}" </dev/null >/dev/null
  cp latex.pdf latex-glyphnames.pdf "$out/pdf/"
)
"${GS:-gs}" -q -dNOPAUSE -dBATCH -sDEVICE=pdfwrite -o "$out/pdf/ghostscript.pdf" ghostscript.ps
swift quartz.swift "$out/pdf/quartz.pdf" "$fonts/NotoSans_400Regular.ttf" "$fonts/NotoSans_700Bold.ttf"

# Fonts, with the layout HarfBuzz gives them
"$py" fonts.py "$out/fonts"
"$py" variable_fonts.py "$out/fonts"
"$py" color_fonts.py "$out/fonts"

# XLSX (SheetJS writes JavaScript dates in local time, so run it in UTC)
TZ=UTC node xlsx.cjs "$out/xlsx"
"$py" xlsx.py "$out/xlsx"

# DOCX and PPTX
node office.cjs "$out"
"$py" office.py "$out"
java -cp "$tools/poi/*" Poi.java "$out"
pandoc document.md -o "$out/docx/pandoc.docx"
pandoc document.md -o "$out/pptx/pandoc.pptx"
pandoc document.md -o "$out/odf/pandoc.odt"
textutil -convert docx -output "$out/docx/textutil.docx" document.html
dotnet build openxml/openxml.csproj -o "$tools/openxml-bin" -p:BaseIntermediateOutputPath="$tools/openxml-obj/" >/dev/null
dotnet "$tools/openxml-bin/openxml.dll" "$out"

# LibreOffice converts document.html, and round-trips the openpyxl workbook and the python-pptx deck
work="$tools/libreoffice"
rm -rf "$work"
mkdir -p "$work"
cp document.html "$work/libreoffice.html"
node right-to-left-odf.cjs "$fonts" "$work/libreoffice-right-to-left.fodt"
cp "$out/xlsx/openpyxl.xlsx" "$work/libreoffice-calc.xlsx"
cp "$out/pptx/python-pptx.pptx" "$work/libreoffice-impress.pptx"
soffice() {
  "${SOFFICE:-soffice}" "-env:UserInstallation=file://$tools/libreoffice-profile" --headless --norestore "$@" >/dev/null
}
(
  cd "$work"
  soffice --convert-to "docx:MS Word 2007 XML" libreoffice.html
  soffice --convert-to odt libreoffice.html
  soffice --convert-to pdf:writer_pdf_Export libreoffice.html
  soffice --convert-to pdf:writer_pdf_Export libreoffice-right-to-left.fodt
  soffice --convert-to "xlsx:Calc Office Open XML" --outdir calc libreoffice-calc.xlsx
  soffice --convert-to ods libreoffice-calc.xlsx
  soffice --convert-to "pptx:Impress Office Open XML" --outdir impress libreoffice-impress.pptx
  soffice --convert-to odp libreoffice-impress.pptx
)
cp "$work/libreoffice.docx" "$out/docx/"
cp "$work/libreoffice.odt" "$out/odf/"
cp "$work/libreoffice.pdf" "$work/libreoffice-right-to-left.pdf" "$out/pdf/"
cp "$work/calc/libreoffice-calc.xlsx" "$out/xlsx/libreoffice.xlsx"
cp "$work/libreoffice-calc.ods" "$out/odf/"
cp "$work/impress/libreoffice-impress.pptx" "$out/pptx/libreoffice.pptx"
cp "$work/libreoffice-impress.odp" "$out/odf/"

# Expected output
"$py" expected_xlsx.py "$out/xlsx"
node expected_docx.cjs "$out/docx"
"$py" expected_office.py "$out"
