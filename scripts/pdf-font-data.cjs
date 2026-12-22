// Writes packages/effect-office/src/internal/pdfFontData.ts:
//   node scripts/pdf-font-data.cjs <node_modules> <agl-aglfn checkout>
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
/** @type {Record<string, any>} */
const fonts = {}
const files = {
  Helvetica: "Helvetica",
  "Helvetica-Bold": "HelveticaBold",
  "Helvetica-Oblique": "HelveticaOblique",
  "Helvetica-BoldOblique": "HelveticaBoldOblique",
  "Times-Roman": "TimesRoman",
  "Times-Bold": "TimesBold",
  "Times-Italic": "TimesItalic",
  "Times-BoldItalic": "TimesBoldItalic",
  Courier: "Courier",
  "Courier-Bold": "CourierBold",
  "Courier-Oblique": "CourierOblique",
  "Courier-BoldOblique": "CourierBoldOblique",
  Symbol: "Symbol",
  ZapfDingbats: "ZapfDingbats"
}
for (const [name, file] of Object.entries(files)) fonts[name] = require(fontsDir + file + ".cjs")
const glyphNames = fonts.Helvetica.glyphNames.split(" ")
const zapf = parse(aglDir + "zapfdingbats.txt", 0, 1)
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
if (chars.some((c) => [...c].length !== 1)) throw new Error("A glyph name maps to more than one character")
// pdf.js follows the PDF specification's "currency" at 0xDB; Mac OS Roman, and Quartz, put the euro there.
const macRomanChars = macRoman.map((n, i) => (i === 0xdb ? "\u20ac" : table.get(n) ?? "\u0000")).join("")
const standardChars = standard.map((n) => table.get(n) ?? "\u0000").join("")
const winAnsiChars = winAnsi.map((n) => table.get(n) ?? "\u0000").join("")
/** @type {(name: string, lookup: Map<string, string>) => string} */
const charOf = (name, lookup) => {
  const char = lookup.get(name) ?? agl.get(name)
  if (char === undefined || [...char].length !== 1) throw new Error(`No single character for ${name}`)
  return char
}
/** @type {(a: ReadonlyArray<number>, b: ReadonlyArray<number>) => boolean} */
const same = (a, b) => a.length === b.length && a.every((v, i) => v === b[i])
for (const name of Object.keys(files)) {
  const font = fonts[name]
  if (name !== "Symbol" && name !== "ZapfDingbats" && font.glyphNames !== fonts.Helvetica.glyphNames) {
    throw new Error(`${name} has other glyphs than Helvetica`)
  }
}
const esc = (s) => JSON.stringify(s).replace(/[\u007f-\uffff]/g, (c) => "\\u" + c.charCodeAt(0).toString(16).padStart(4, "0"))
const list = (values) => `[${values.join(", ")}]`
const kerning = (font) =>
  `[${font.kernPairs.map((v) => Array.isArray(v) ? list(v) : String(v)).join(", ")}]`
// Faces that share the widths and kerning of another face only differ in bounding box
const shared = {
  "Helvetica-Oblique": "Helvetica",
  "Helvetica-BoldOblique": "Helvetica-Bold",
  "Courier-Bold": "Courier",
  "Courier-Oblique": "Courier",
  "Courier-BoldOblique": "Courier"
}
for (const [face, base] of Object.entries(shared)) {
  if (!same(fonts[face].glyphWidths, fonts[base].glyphWidths) || !same(fonts[face].kernPairs.flat(), fonts[base].kernPairs.flat())) {
    throw new Error(`${face} differs from ${base}`)
  }
}
const ident = (name) => name.replace(/-(\w)/g, (_, c) => c.toUpperCase()).replace(/^\w/, (c) => c.toLowerCase())
const latinChars = glyphNames.map((n) => charOf(n, table)).join("")
const metrics = (font) =>
  `bbox: ${list(font.bbox)}, ascender: ${font.ascender}, descender: ${font.descender}, capHeight: ${font.capHeight}, xHeight: ${font.xHeight}`
let data = ""
for (const name of Object.keys(files)) {
  if (name in shared) continue
  const font = fonts[name]
  const own = name === "Symbol" || name === "ZapfDingbats"
  const glyphChars = own
    ? esc(font.glyphNames.split(" ").map((n) => charOf(n, name === "ZapfDingbats" ? zapf : table)).join(""))
    : "standardFontChars"
  data += `\nconst ${ident(name)}: StandardFontData = {
  ${metrics(font)},
  chars: ${glyphChars},
  widths: ${list(font.glyphWidths)},
  kerning: ${kerning(font)}${own ? `,\n  codes: ${list(font.glyphCodes)}` : ""}
}
`
}
const entriesOut = Object.keys(files).map((name) =>
  name in shared
    ? `  ${esc(name)}: { ...${ident(shared[name])}, bbox: ${list(fonts[name].bbox)} }`
    : `  ${esc(name)}: ${ident(name)}`
).join(",\n")
let out = `// Generated data for reading and writing PDF text with the standard 14 fonts. Do not edit by hand.
//
// Glyph names come from the Adobe Glyph List For New Fonts, the Adobe Glyph List and the ITC Zapf
// Dingbats Glyph List (https://github.com/adobe-type-tools/agl-aglfn, BSD-3-Clause, copyright Adobe).
// Metrics, widths and kerning are from Adobe's Core 14 AFM files, which may be used, copied and
// distributed for any purpose.

/** Glyph names sorted by name, separated by spaces; \`glyphNameChars\` holds the character for each. */
export const glyphNames = ${esc(names)}

export const glyphNameChars = ${esc(chars.join(""))}

/** Adobe StandardEncoding, one character per code; NUL marks an unused code. */
export const standardEncoding = ${esc(standardChars)}

/** Mac OS Roman as PDF uses it (euro at 0xDB), one character per code; NUL marks an unused code. */
export const macRomanEncoding = ${esc(macRomanChars)}

/** WinAnsiEncoding, one character per code; NUL marks an unused code. */
export const winAnsiEncoding = ${esc(winAnsiChars)}

/** The characters of the Latin standard fonts (Helvetica, Times and Courier), in glyph order. */
export const standardFontChars = ${esc(latinChars)}

/** Metrics of one standard font, in 1/1000 em. */
export interface StandardFontData {
  readonly bbox: readonly [number, number, number, number]
  readonly ascender: number
  readonly descender: number
  readonly capHeight: number
  readonly xHeight: number
  /** The character of each glyph, in glyph order. */
  readonly chars: string
  /** The advance width of each glyph. */
  readonly widths: ReadonlyArray<number>
  /**
   * Kerning pairs, as an amount followed by the pairs it applies to. Each pair is
   * \`left * glyphCount + right\`, delta-encoded from the previous pair of that amount.
   */
  readonly kerning: ReadonlyArray<number | ReadonlyArray<number>>
  /** For a font with its own encoding (Symbol, ZapfDingbats), the code of each glyph. */
  readonly codes?: ReadonlyArray<number> | undefined
}
${data}
/** The standard 14 fonts by PostScript name. */
export const standardFontData = {
${entriesOut}
} as const
`
fs.writeFileSync(target, out)
