/**
 * What the characters of symbol fonts look like. Text in Wingdings has the letter "ü" where it
 * shows a check mark, so its characters mean nothing without the font.
 *
 * @internal
 */
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"

/** A glyph of Symbol or Zapf Dingbats that looks like one of a symbol font. */
export interface SymbolForm {
  readonly font: "Symbol" | "ZapfDingbats"
  readonly text: string
  /** The code of the glyph, for Symbol, whose codes are those of the font. */
  readonly code?: number | undefined
  /** How large it is next to the glyph of the standard font, and how wide its place is. */
  readonly scale?: number | undefined
  readonly width?: number | undefined
}

/** Codes, in hexadecimal, each with a sign that looks the same; `*` after it makes it small. */
type Codes = Readonly<Record<string, string>>

const wingdings: Codes = {
  "21": "✏",
  "22": "✂",
  "23": "✁",
  "28": "☎",
  "29": "✆",
  "2a": "✉",
  "3f": "✍",
  "41": "✌",
  "46": "☞",
  "54": "❄",
  "55": "✞",
  "57": "✠",
  "58": "✠",
  "59": "✡",
  "6c": "●",
  "6d": "❍",
  "6e": "■",
  "6f": "❑",
  "70": "❑",
  "71": "❑",
  "72": "❒",
  "73": "◆*",
  "74": "◆*",
  "75": "◆",
  "76": "❖",
  "77": "◆*",
  "7b": "❀",
  "7c": "✿",
  "7d": "❝",
  "7e": "❞",
  "81": "①",
  "82": "②",
  "83": "③",
  "84": "④",
  "85": "⑤",
  "86": "⑥",
  "87": "⑦",
  "88": "⑧",
  "89": "⑨",
  "8a": "⑩",
  "8c": "❶",
  "8d": "❷",
  "8e": "❸",
  "8f": "❹",
  "90": "❺",
  "91": "❻",
  "92": "❼",
  "93": "❽",
  "94": "❾",
  "95": "❿",
  "9e": "•*",
  "9f": "•",
  a0: "•",
  a1: "❍",
  a2: "❍",
  a7: "■*",
  a8: "❑",
  aa: "✦",
  ab: "★",
  ac: "✶",
  ad: "✴",
  ae: "✹",
  af: "✵",
  b5: "✪",
  b6: "✰",
  d8: "➢",
  dc: "➲",
  df: "←",
  e0: "→",
  e1: "↑",
  e2: "↓",
  e8: "➔",
  ef: "⇐",
  f0: "⇒",
  f1: "⇑",
  f2: "⇓",
  f3: "⇔",
  fb: "✗",
  fc: "✓",
  fd: "✗",
  fe: "✓"
}

const others: Readonly<Record<string, Codes>> = {
  wingdings,
  "wingdings 2": {
    "4f": "✗",
    "50": "✓",
    "51": "✗",
    "52": "✓",
    "95": "•",
    "96": "•",
    "97": "●*",
    "98": "●",
    "9e": "■*",
    "9f": "■*",
    a0: "■*",
    a1: "■",
    a2: "■",
    a3: "❑"
  },
  "wingdings 3": {
    "22": "→",
    "70": "▲",
    "71": "▼",
    "74": "➤",
    "75": "➤",
    "7d": "➤",
    "80": "➤",
    "81": "▲",
    "82": "▼"
  },
  webdings: { "34": "➤", "35": "▲", "36": "▼", "61": "✓", "67": "■", "6e": "●", "72": "✗", "3d": "●" }
}

const inSymbol = /[•←→↑↓⇐⇒⇑⇓⇔]/

/** What a symbol font shows for a character, or `undefined` for a font that has letters. */
export const symbolForms = (family: string): ((char: string) => SymbolForm | undefined) | undefined => {
  const name = Str.toLowerCase(family)
  const codes = Record.has(others, name) ? others[name]! : undefined
  if (codes === undefined && name !== "symbol") return undefined
  return (char) => {
    // Files write these characters by their code, or in a private range that starts at F000
    const point = Option.getOrElse(Str.codePointAt(0)(char), () => 0)
    const code = Num.between({ minimum: 0xf000, maximum: 0xf0ff })(point) ? point - 0xf000 : point
    if (codes === undefined) {
      return code > 0xff ? { font: "Symbol", text: char } : { font: "Symbol", text: char, code }
    }
    const sign = codes[code.toString(16)]
    if (sign === undefined) return undefined
    const small = Str.endsWith("*")(sign)
    const text = small ? Str.slice(0, -1)(sign) : sign
    return {
      font: inSymbol.test(text) ? "Symbol" : "ZapfDingbats",
      text,
      ...(small ? { scale: 0.6, width: 0.65 } : {})
    }
  }
}
