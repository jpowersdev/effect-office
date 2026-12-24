/**
 * What shaping needs to know of characters.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import { mirrored } from "../bidi.ts"
import { readCharacterRuns } from "../characterRuns.ts"
import { combiningClassRuns } from "../combiningClassData.ts"
import { category, type Glyph, type GlyphBuffer, isMarkCategory, scratch, unicodeBits } from "./buffer.ts"
import { rememberNumber } from "./memo.ts"
import { newCharacterRuns, newMirrors, newScripts } from "./newCharacterData.ts"
import { codeOf, isWithin } from "./numbers.ts"

// More characters than any text but a dictionary has
const maxKept = 16_384

const remember = <A>(find: (code: number) => A): (code: number) => A => {
  const known = new Map<number, A>()
  return (code) => {
    const own = known.get(code)
    if (own !== undefined || known.has(code)) return own as A
    const found = find(code)
    if (known.size < maxKept) known.set(code, found)
    return found
  }
}

const isCharacter = (code: number): boolean => code <= 0x10ffff && (!isWithin(code, 0xd800, 0xdfff))
const charOf = (code: number): string => String.fromCodePoint(code)
const codesOf = (text: string): Array<number> => Array.from(text, codeOf)

const categoryNames = "Ll Lo Mn Lu Mc Nd Po So Sm Zs Lm Cf No Ps Pe Pd Sk Sc Me Nl Lt Pc Pi Pf Cc Co Zl Zp Cs Cn"
const categoryOrder = "Cc Cf Cn Co Cs Ll Lm Lo Lt Lu Mc Me Mn Nd Nl No Pc Pd Pe Pf Pi Po Ps Sc Sk Sm So Zl Zp Zs"
const categories = Arr.map(
  Str.split(" ")(categoryNames),
  (name) => ({ matches: new RegExp(`^\\p{${name}}$`, "u"), value: Str.split(" ")(categoryOrder).indexOf(name) })
)

let added: ((code: number) => number) | undefined
/** What is known of a character that the runtime does not know yet. */
const newCharacter = (code: number): number => (added ??= readCharacterRuns(newCharacterRuns))(code)

/** The general category, as one of the numbers of `category`. */
export const categoryOf = rememberNumber((code): number => {
  if (code > 0x10ffff) return category.unassigned
  const char = charOf(code)
  for (const { matches, value } of categories) {
    if (value !== category.unassigned && matches.test(char)) return value
  }
  return newCharacter(code) & 0x1f || category.unassigned
})

// Orders Hebrew points as fonts expect them, Arabic shadda before vowels, and the like
const orders: ReadonlyMap<number, number> = new Map([
  [10, 22],
  [11, 15],
  [12, 16],
  [13, 17],
  [14, 23],
  [15, 18],
  [16, 19],
  [17, 20],
  [18, 21],
  [19, 14],
  [20, 24],
  [21, 12],
  [22, 25],
  [23, 13],
  [24, 10],
  [25, 11],
  [27, 28],
  [28, 29],
  [29, 30],
  [30, 31],
  [31, 32],
  [32, 33],
  [33, 27],
  [84, 4],
  [91, 5],
  [103, 3],
  [130, 132],
  [132, 131]
])

let classes: ((code: number) => number) | undefined

/** The combining class of a mark, changed so that marks sort the way fonts expect. */
export const combiningClassOf = (code: number): number => {
  if (code < 0x300) return 0
  if (code === 0x1a60 || code === 0x0fc6) return 254
  if (code === 0x0f39) return 127
  classes ??= readCharacterRuns(combiningClassRuns)
  const own = classes(code)
  return orders.get(own) ?? own
}

export const isVariationSelector = (code: number): boolean =>
  isWithin(code, 0xfe00, 0xfe0f) || isWithin(code, 0xe0100, 0xe01ef)

/** Characters without a look of their own: joiners, direction marks, break hints, selectors. */
const ignorable: ReadonlyArray<readonly [first: number, last: number]> = [
  [0xad, 0xad],
  [0x34f, 0x34f],
  [0x61c, 0x61c],
  [0x17b4, 0x17b5],
  [0x180b, 0x180f],
  [0x200b, 0x200f],
  [0x202a, 0x202e],
  [0x2060, 0x206f],
  [0xfe00, 0xfe0f],
  [0xfeff, 0xfeff],
  [0xfff0, 0xfff8],
  [0x1d173, 0x1d17a],
  [0xe0000, 0xe0fff]
]
const isIgnorable = (code: number): boolean => {
  for (const range of ignorable) if (isWithin(code, range[0], range[1])) return true
  return false
}

const isHidden = (code: number): boolean =>
  code === 0x34f || isWithin(code, 0x180b, 0x180d) || code === 0x180f || isWithin(code, 0xe0020, 0xe007f)

/** The bits of `Glyph.unicode` for a character. */
const bitsOf = rememberNumber((code): number => {
  let bits = categoryOf(code)
  if (isIgnorable(code)) {
    bits |= unicodeBits.ignorable
    if (code === 0x200c) bits |= unicodeBits.nonJoiner
    else if (code === 0x200d) bits |= unicodeBits.joiner
    else if (isHidden(code)) bits |= unicodeBits.hidden
  }
  if (isMarkCategory(bits & unicodeBits.category)) bits |= unicodeBits.continuation | (combiningClassOf(code) << 8)
  return bits
})

/** Notes on a glyph what is known of its character. */
export const describe = (buffer: GlyphBuffer, glyph: Glyph): void => {
  const bits = bitsOf(glyph.id)
  glyph.unicode = bits
  if (bits > unicodeBits.category) {
    if ((bits & unicodeBits.ignorable) !== 0) {
      buffer.scratch |= glyph.id === 0x34f ? scratch.ignorables | scratch.graphemeJoiner : scratch.ignorables
    }
    if ((bits & unicodeBits.continuation) !== 0) buffer.scratch |= scratch.continuations
  }
}

export const setContinuation = (buffer: GlyphBuffer, glyph: Glyph): void => {
  buffer.scratch |= scratch.continuations
  glyph.unicode |= unicodeBits.continuation
}

const pictographic = /^\p{Extended_Pictographic}$/u
export const isPictographic = remember((code) => isCharacter(code) && pictographic.test(charOf(code)))

const newPairs = codesOf(newMirrors)

/** The character that is the mirror image of another, or the character itself. */
export const mirrorOf = rememberNumber((code): number =>
  newPairs.includes(code)
    ? newPairs[newPairs.indexOf(code) ^ 1]!
    : isCharacter(code)
    ? codeOf(mirrored(charOf(code))) :
    code
)

const uprightFrom = "\u2013\u2014\u2025\u2026\u3001\u3002\u3008\u3009\u300a\u300b\u300c\u300d\u300e\u300f\u3010\u3011" +
  "\u3014\u3015\u3016\u3017\ufe4f\uff01\uff08\uff09\uff0c\uff1a\uff1b\uff1f\uff3b\uff3d\uff3f\uff5b\uff5d"
const uprightTo = "\ufe32\ufe31\ufe30\ufe19\ufe11\ufe12\ufe3f\ufe40\ufe3d\ufe3e\ufe41\ufe42\ufe43\ufe44\ufe3b\ufe3c" +
  "\ufe39\ufe3a\ufe17\ufe18\ufe34\ufe15\ufe35\ufe36\ufe10\ufe13\ufe14\ufe16\ufe47\ufe48\ufe33\ufe37\ufe38"
const upright: ReadonlyMap<number, number> = new Map(Arr.zip(codesOf(uprightFrom), codesOf(uprightTo)))

/** The character that stands for another in vertical text, if there is one. */
export const verticalOf = (code: number): number | undefined => upright.get(code)

/** The kinds of spaces a font may leave out. Those up to 16 are that part of an em. */
export const spaces = { fourOfEighteen: 17, plain: 18, figure: 19, punctuation: 20, narrow: 21 } as const

const spaceKinds: ReadonlyMap<number, number> = new Map([
  [0x20, spaces.plain],
  [0xa0, spaces.plain],
  [0x2000, 2],
  [0x2001, 1],
  [0x2002, 2],
  [0x2003, 1],
  [0x2004, 3],
  [0x2005, 4],
  [0x2006, 6],
  [0x2007, spaces.figure],
  [0x2008, spaces.punctuation],
  [0x2009, 5],
  [0x200a, 16],
  [0x202f, spaces.narrow],
  [0x205f, spaces.fourOfEighteen],
  [0x3000, 1]
])
export const spaceKindOf = (code: number): number => spaceKinds.get(code) ?? 0

// Taking characters apart

/** What characters of three parts start with, where Unicode keeps that start apart as well. */
const starts: ReadonlyMap<number, number> = new Map([
  [0xfb2c, 0xfb49],
  [0xfb2d, 0xfb49],
  [0x1d160, 0x1d15f],
  [0x1d161, 0x1d15f],
  [0x1d162, 0x1d15f],
  [0x1d163, 0x1d15f],
  [0x1d164, 0x1d15f],
  [0x1d1bd, 0x1d1bb],
  [0x1d1be, 0x1d1bc],
  [0x1d1bf, 0x1d1bb],
  [0x1d1c0, 0x1d1bc]
])

/** The one or two characters a character is made of. */
export type Parts = readonly [first: number, second: number | undefined]

const partsOf = remember((code): Parts | undefined => {
  if (!isCharacter(code)) return undefined
  const char = charOf(code)
  const whole = codesOf(Str.normalize("NFC")(char))
  if (whole.length === 1 && whole[0] !== code) return [whole[0]!, undefined]
  const parts = codesOf(Str.normalize("NFD")(char))
  if (parts.length === 1) return undefined
  const last = parts[parts.length - 1]!
  const start = starts.get(code)
  if (start !== undefined) return [start, last]
  const first = codesOf(Str.normalize("NFC")(Arr.join(Arr.map(parts.slice(0, -1), charOf), "")))
  return first.length === 1 ? [first[0]!, last] : undefined
})

export const takeApart = (code: number): Parts | undefined => code < 0xc0 ? undefined : partsOf(code)

/** The character that two characters make together. */
export const putTogether = (first: number, second: number): number | undefined =>
  isCharacter(first) && isCharacter(second) ? wholeOf(first * pairBase + second) : undefined

const pairBase = 0x110000
const wholeOf = remember((pair): number | undefined => {
  const first = Math.floor(pair / pairBase)
  const second = pair % pairBase
  const whole = codesOf(Str.normalize("NFC")(charOf(first) + charOf(second)))
  if (whole.length !== 1) return undefined
  const parts = takeApart(whole[0]!)
  return parts !== undefined && parts[0] === first && parts[1] === second ? whole[0] : undefined
})

// Scripts

const scriptCodes = "Latn Hani Hira Kana Hang Cyrl Arab Grek Hebr Deva Thai Armn Beng Geor Gujr Guru Knda Laoo Mlym " +
  "Orya Taml Telu Tibt Bopo Brai Cans Cher Ethi Khmr Mong Mymr Ogam Runr Sinh Syrc Thaa Yiii Dsrt Goth Ital Buhd " +
  "Hano Tglg Tagb Cprt Limb Linb Osma Shaw Tale Ugar Bugi Copt Glag Khar Talu Xpeo Sylo Tfng Bali Xsux Nkoo Phag " +
  "Phnx Cari Cham Kali Lepc Lyci Lydi Olck Rjng Saur Sund Vaii Avst Bamu Egyp Armi Phli Prti Java Kthi Lisu Mtei " +
  "Sarb Orkh Samr Lana Tavt Batk Brah Mand Cakm Merc Mero Plrd Shrd Sora Takr Bass Aghb Dupl Elba Gran Khoj Sind " +
  "Lina Mahj Mani Mend Modi Mroo Nbat Narb Perm Hmng Palm Pauc Phlp Sidd Tirh Wara Ahom Hluw Hatr Mult Hung Sgnw " +
  "Adlm Bhks Marc Osge Tang Newa Gonm Nshu Soyo Zanb Dogr Gong Rohg Maka Medf Sogo Sogd Elym Nand Hmnp Wcho Chrs " +
  "Diak Kits Yezi Cpmn Ougr Tnsa Toto Vith Kawi Nagm Gara Gukh Krai Onao Sunu Todr Tutg Berf Sidt Tayo Tols"

const scriptTests = (): ReadonlyArray<{ readonly matches: RegExp; readonly script: string }> =>
  Arr.flatMap(Str.split(" ")(scriptCodes), (script) => {
    try {
      return [{ matches: new RegExp(`^\\p{Script=${script}}$`, "u"), script }]
    } catch {
      // A script that Unicode has had for less time than the runtime
      return []
    }
  })
const newScriptNames = Str.split(" ")(newScripts)
let scripts: ReturnType<typeof scriptTests> | undefined
const shared = /^[\p{Script=Zyyy}\p{Script=Zinh}\p{Script=Zzzz}]$/u

/**
 * The script of a character by its code in ISO 15924, or `undefined` for one that goes with any
 * script or none.
 */
export const scriptOf = (code: number): string | undefined => scriptsByCode(code) || undefined

const scriptsByCode = remember((code): string => {
  if (code < 0x80) return isWithin(code, 0x41, 0x5a) || isWithin(code, 0x61, 0x7a) ? "Latn" : ""
  if (!isCharacter(code)) return ""
  const char = charOf(code)
  if (shared.test(char)) return newScriptNames[(newCharacter(code) >> 5) - 1] ?? ""
  scripts ??= scriptTests()
  for (const { matches, script } of scripts) if (matches.test(char)) return script
  return ""
})

const rightToLeft: ReadonlySet<string> = new Set(
  Str.split(" ")(
    "Arab Hebr Syrc Thaa Cprt Khar Phnx Nkoo Lydi Avst Armi Phli Prti Sarb Orkh Samr Mand Merc Mero Mani Mend Nbat " +
      "Narb Palm Phlp Hatr Adlm Rohg Sogo Sogd Elym Chrs Yezi Ougr Gara Sidt"
  )
)
const eitherWay: ReadonlySet<string> = new Set(["Hung", "Ital", "Runr", "Tfng"])

/** The direction a script is written in, or `undefined` for one written either way. */
export const scriptDirection = (script: string | undefined): "ltr" | "rtl" | undefined =>
  script === undefined
    ? "ltr"
    : rightToLeft.has(script)
    ? "rtl"
    : eitherWay.has(script)
    ? undefined
    : "ltr"
