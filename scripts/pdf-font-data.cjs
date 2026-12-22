// Writes packages/effect-office/src/internal/pdfFontData.ts:
//   node scripts/pdf-font-data.cjs <node_modules> <agl-aglfn checkout> && pnpm dprint fmt
// <node_modules> holds pdfjs-dist (for the encoding tables) and pdfkit (for the standard 14 widths);
// <agl-aglfn checkout> is https://github.com/adobe-type-tools/agl-aglfn.
const fs = require("fs")
const path = require("path")
const nm = path.resolve(process.argv[2]) + "/"
const aglDir = path.resolve(process.argv[3]) + "/"
const target = path.join(__dirname, "../packages/effect-office/src/internal/pdfFontData.ts")
// AGL (BSD-3-Clause, Adobe): name -> unicode
const parse = (file, nameCol, codeCol) => {
  const m = new Map()
  for (const line of fs.readFileSync(file, "utf8").split("\n")) {
    if (line === "" || line.startsWith("#")) continue
    const cols = line.split(";")
    m.set(cols[nameCol], cols[codeCol].split(" ").map((h) => String.fromCodePoint(parseInt(h, 16))).join(""))
  }
  return m
}
const aglfn = parse(aglDir + "aglfn.txt", 1, 0)
const agl = parse(aglDir + "glyphlist.txt", 0, 1)
// StandardEncoding names from pdf.js's table
const worker = fs.readFileSync(nm + "pdfjs-dist/build/pdf.worker.mjs", "utf8")
const enc = (name) => JSON.parse(worker.match(new RegExp(name + " = (\\[[^\\]]*\\])"))[1])
const standard = enc("StandardEncoding")
const macRoman = enc("MacRomanEncoding")
const winAnsi = enc("WinAnsiEncoding")
const fontsDir = nm + "pdfkit/js/standard-fonts/"
const fonts = {}
for (const f of ["Helvetica", "HelveticaBold", "HelveticaOblique", "HelveticaBoldOblique", "TimesRoman", "TimesBold", "TimesItalic", "TimesBoldItalic"]) {
  const m = require(fontsDir + f + ".cjs")
  fonts[f] = m
}
const glyphNames = fonts.Helvetica.glyphNames.split(" ")
const wanted = new Set([...standard, ...macRoman, ...winAnsi, ...glyphNames, "ff", "fi", "fl", "ffi", "ffl", "dotlessj", "dotlessi"].filter((name) => name !== ""))
const table = new Map(aglfn)
for (const n of wanted) {
  if (!table.has(n)) {
    if (agl.has(n)) table.set(n, agl.get(n))
    else console.error("missing", n)
  }
}
// names in one string: "name:char" pairs separated by spaces would need escaping; use two parallel strings
const entries = [...table.entries()].sort((a, b) => (a[0] < b[0] ? -1 : 1))
const names = entries.map((e) => e[0]).join(" ")
const chars = entries.map((e) => e[1])
if (chars.some((c) => [...c].length !== 1)) console.error("multi-char", entries.filter((e) => [...e[1]].length !== 1))
// pdf.js follows the PDF specification's "currency" at 0xDB; Mac OS Roman, and Quartz, put the euro there.
const macRomanChars = macRoman.map((n, i) => (i === 0xdb ? "\u20ac" : table.get(n) ?? "\u0000")).join("")
const standardChars = standard.map((n) => table.get(n) ?? "\u0000").join("")
// widths per glyph name order
const widthChars = glyphNames.map((n) => table.get(n))
if (widthChars.includes(undefined) === true) throw new Error("A standard font glyph name is not in the glyph list")
/** @type {(a: ReadonlyArray<number>, b: ReadonlyArray<number>) => boolean} */
const same = (a, b) => a.every((v, i) => v === b[i])
if (same(fonts.Helvetica.glyphWidths, fonts.HelveticaOblique.glyphWidths) === false) throw new Error("Helvetica-Oblique differs")
if (same(fonts.HelveticaBold.glyphWidths, fonts.HelveticaBoldOblique.glyphWidths) === false) {
  throw new Error("Helvetica-BoldOblique differs")
}
const esc = (s) => JSON.stringify(s).replace(/[\u007f-\uffff]/g, (c) => "\\u" + c.charCodeAt(0).toString(16).padStart(4, "0"))
let out = `// Generated data for reading PDF text. Do not edit by hand.
//
// Glyph names come from the Adobe Glyph List For New Fonts and the Adobe Glyph List
// (https://github.com/adobe-type-tools/agl-aglfn, BSD-3-Clause, copyright Adobe Systems Incorporated).
// Widths are the advance widths of the standard 14 fonts from Adobe's Core 14 AFM files,
// which may be used, copied and distributed for any purpose.

/** Glyph names sorted by name, separated by spaces; \`glyphNameChars\` holds the character for each. */
export const glyphNames = ${esc(names)}

export const glyphNameChars = ${esc(chars.join(""))}

/** Adobe StandardEncoding, one character per code; NUL marks an unused code. */
export const standardEncoding = ${esc(standardChars)}

/** Mac OS Roman as PDF uses it (euro at 0xDB), one character per code; NUL marks an unused code. */
export const macRomanEncoding = ${esc(macRomanChars)}

/** The characters \`standardFontWidths\` gives widths for, in order. */
export const standardFontChars = ${esc(widthChars.join(""))}

/** Advance widths in 1/1000 em, in \`standardFontChars\` order. Oblique faces share the upright widths. */
export const standardFontWidths = {
  Helvetica: [${fonts.Helvetica.glyphWidths.join(", ")}],
  "Helvetica-Bold": [${fonts.HelveticaBold.glyphWidths.join(", ")}],
  "Times-Roman": [${fonts.TimesRoman.glyphWidths.join(", ")}],
  "Times-Bold": [${fonts.TimesBold.glyphWidths.join(", ")}],
  "Times-Italic": [${fonts.TimesItalic.glyphWidths.join(", ")}],
  "Times-BoldItalic": [${fonts.TimesBoldItalic.glyphWidths.join(", ")}]
} as const
`
fs.writeFileSync(target, out)
