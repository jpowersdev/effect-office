// Writes right-to-left.html's text as a flat OpenDocument file with its fonts inside, because
// LibreOffice does not read the fonts of an HTML file. Usage: node right-to-left-odf.cjs <fonts> <out.fodt>
const { readFileSync, writeFileSync } = require("node:fs")

const [, , fonts, out] = process.argv
const face = (name, file) =>
  `<style:font-face style:name="${name}" svg:font-family="'${name}'"><svg:font-face-src>` +
  `<svg:font-face-uri loext:font-style="normal" loext:font-weight="normal"><office:binary-data>` +
  readFileSync(`${fonts}/${file}`).toString("base64") +
  `</office:binary-data><svg:font-face-format svg:string="truetype"/></svg:font-face-uri>` +
  `</svg:font-face-src></style:font-face>`

// A face that takes from the other fonts what its own has not
const list = (name) =>
  `<style:font-face style:name="${name} list" svg:font-family="&apos;${name}&apos;;&apos;Noto Sans Hebrew&apos;;&apos;Noto Sans&apos;"/>`

const html = readFileSync(`${__dirname}/right-to-left.html`, "utf8")
const paragraphs = [...html.matchAll(/<p dir="(\w+)">(.*?)<\/p>/g)]
const rows = [...html.matchAll(/<tr>(.*?)<\/tr>/g)].map(([, row]) => [...row.matchAll(/<td>(.*?)<\/td>/g)].map((m) => m[1]))
const styleOf = (text) => /[\u0600-\u06ff]/.test(text) ? "arabic" : "hebrew"

// A style names one font for all complex scripts, so Hebrew beside Arabic needs its own
const withSpans = (text) =>
  styleOf(text) === "hebrew"
    ? text
    : text.replace(/[\u0590-\u05ff]+( [\u0590-\u05ff]+)*/g, (found) => `<text:span text:style-name="span">${found}</text:span>`)

const style = (name, complex, mode) =>
  `<style:style style:name="${name}" style:family="paragraph"><style:paragraph-properties ` +
  `style:writing-mode="${mode}"/><style:text-properties style:font-name="Noto Sans" ` +
  `style:font-name-complex="${complex} list" fo:font-size="12pt" style:font-size-complex="12pt"/></style:style>`

writeFileSync(
  out,
  `<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"
 office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
<office:font-face-decls>${face("Noto Sans", "NotoSans_400Regular.ttf")}${
    face("Noto Sans Hebrew", "NotoSansHebrew_400Regular.ttf")
  }${face("Noto Naskh Arabic", "NotoNaskhArabic_400Regular.ttf")}${list("Noto Sans Hebrew")}${list("Noto Naskh Arabic")}</office:font-face-decls>
<office:automatic-styles>${style("hebrew", "Noto Sans Hebrew", "rl-tb")}${style("arabic", "Noto Naskh Arabic", "rl-tb")}${
    style("ltr", "Noto Naskh Arabic", "lr-tb")
  }<style:style style:name="span" style:family="text"><style:text-properties style:font-name-complex="Noto Sans Hebrew list"/></style:style>
<style:style style:name="table" style:family="table"><style:table-properties style:writing-mode="rl-tb"/></style:style>
</office:automatic-styles>
<office:body><office:text>${
    paragraphs.map(([, dir, text]) => `<text:p text:style-name="${dir === "ltr" ? "ltr" : styleOf(text)}">${withSpans(text)}</text:p>`)
      .join("")
  }<table:table table:style-name="table"><table:table-column table:number-columns-repeated="3"/>${
    rows.map((row) =>
      `<table:table-row>${
        row.map((cell) => `<table:table-cell><text:p text:style-name="hebrew">${cell}</text:p></table:table-cell>`).join("")
      }</table:table-row>`
    ).join("")
  }</table:table></office:text></office:body></office:document>
`
)
