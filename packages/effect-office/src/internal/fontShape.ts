/**
 * Turns text into the glyphs that show it: splits text by script and direction, picks glyphs
 * for characters, and applies the font's substitutions and positioning.
 *
 * Covers scripts whose letters keep their order, written either way: Latin, Greek, Cyrillic,
 * Hebrew, Arabic, Chinese, Japanese, Korean and the like.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { useArabicForms } from "./arabicForms.ts"
import { formsOf, joiningForms, reorderArabicMarks, reorderHebrewMarks } from "./arabicJoining.ts"
import { bidiClass, lineLevels, mirrored, resolveBidi, visualOrder } from "./bidi.ts"
import { type FeatureUse, type LayoutGlyph, makeGlyph, type RunOptions } from "./fontLayout.ts"
import { placeMarks } from "./fontMarks.ts"
import { isMark, joinHebrew, markPlace, normalizeFor, type Ordered } from "./fontNormalize.ts"
import { rememberByCharacter } from "./remember.ts"
import type { ParsedFont } from "./ttf.ts"

/** A glyph where text puts it. Lengths are in font units. */
export interface ShapedGlyph {
  readonly id: number
  /** The characters the glyph stands for; empty when the glyph before it stands for them. */
  readonly text: string
  /** How far the next glyph is, kerning included. */
  readonly xAdvance: number
  /** Where to draw the glyph from its place on the line; marks sit above or below letters. */
  readonly xOffset: number
  readonly yOffset: number
}

export interface ShapeOptions {
  /** Turns OpenType features on or off by tag. A number above 1 picks an alternate. */
  readonly features?: Readonly<Record<string, boolean | number>> | undefined
  /** The language of the text, as in HTML: `"tr"`, `"sr-Cyrl"`. */
  readonly language?: string | undefined
  /** Which way the line runs. Left out, its first letter decides. */
  readonly direction?: "ltr" | "rtl" | undefined
}

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

const common = ["abvm", "blwm", "ccmp", "locl", "mark", "mkmk", "rlig"]
const horizontal = ["calt", "clig", "curs", "dist", "kern", "liga", "rclt"]
const connected = ["ccmp", "locl", "rlig", "calt", "liga", "clig", "mset", ...joiningForms]

type Features = ReadonlyArray<readonly [tag: string, value: number]>

/** What fonts apply, in the order they apply it, changed by what the caller asks for. */
const stagesOf = (wanted: Features, joins: boolean, rightToLeft: boolean): Pick<RunOptions, "positioning" | "stages"> => {
  const first = [...(rightToLeft ? ["rtla", "rtlm"] : ["ltra", "ltrm"]), "Harf", "HARF"]
  const last = ["Buzz", "BUZZ", ...common, ...horizontal]
  // Connected letters take their forms one form after another, before any ligature
  const tags = joins
    ? [
      ["rvrn"],
      [...first, "stch"],
      ["ccmp", "locl"],
      ...Arr.map(joiningForms, (form) => [form]),
      ["rlig"],
      ["calt"],
      ["liga", "clig", "mset", ...last]
    ]
    : [["rvrn"], [...first, ...last]]
  const asked = new Map(wanted)
  const placed = new Set<string>()
  const lists = Arr.map(tags, (list, i) => {
    const isLast = i === tags.length - 1
    const features = new Map<string, FeatureUse>()
    for (const tag of isLast ? [...list, ...asked.keys()] : list) {
      if (placed.has(tag)) continue
      placed.add(tag)
      const value = asked.get(tag)
      const isForm = Arr.some(joiningForms, (form) => form === tag)
      features.set(tag, {
        value: value ?? 1,
        only: value !== undefined ? undefined : isForm ? "form" : tag === "rtlm" ? "unturned" : undefined,
        stopsAtJoiner: joins && Arr.contains(connected, tag)
      })
    }
    return features
  })
  const every = new Map(Arr.flatMap(lists, (features) => [...features]))
  return { stages: Arr.map(lists, (features) => ({ features })), positioning: { features: every } }
}

/** Finds how to lay out runs with the same options: by script, own direction and line direction. */
type Planner = (scripts: ReadonlyArray<string>, own: boolean, rightToLeft: boolean) => RunOptions

const plannersByOptions = new Map<string, Planner>()

const plannerOf = (options: ShapeOptions | undefined): Planner => {
  const wanted = Arr.map(Record.toEntries(options?.features ?? {}), ([tag, value]): readonly [string, number] => [
    tag,
    value === true ? 1 : typeof value === "number" && value > 0 ? Math.trunc(value) : 0
  ])
  const key = `${options?.language ?? ""} ${Arr.join(Arr.map(wanted, ([tag, value]) => `${tag}=${value}`), ";")}`
  const known = plannersByOptions.get(key)
  if (known !== undefined) return known
  const language = languageTag(options?.language)
  const byScript = new Map<ReadonlyArray<string>, Array<RunOptions | undefined>>()
  const planner: Planner = (scripts, own, rightToLeft) => {
    const plans = byScript.get(scripts) ?? []
    byScript.set(scripts, plans)
    const at = (own ? 2 : 0) + (rightToLeft ? 1 : 0)
    const script = scripts[0] ?? ""
    return plans[at] ??= {
      ...stagesOf(wanted, joining.has(script), rightToLeft),
      scripts,
      language,
      rightToLeft: own,
      needsScript: script === "hebr" ? "hebr" : undefined
    }
  }
  if (plannersByOptions.size < 256) plannersByOptions.set(key, planner)
  return planner
}

/** OpenType tags of the languages with a two-letter code, and of others where the tag is not their code in capitals. */
const languageTags: ReadonlyMap<string, string> = new Map(
  Arr.map(
    Str.split(" ")(
      "aa=AFR ab=ABK af=AFK ak=AKA am=AMH an=ARG ar=ARA as=ASM av=AVR ay=AYM az=AZE ba=BSH be=BEL bg=BGR " +
        "bi=BIS bm=BMB bn=BEN bo=TIB br=BRE bs=BOS ca=CAT ce=CHE ch=CHA co=COS cr=CRE crh=CRT cs=CSY cu=CSL " +
        "cv=CHU cy=WEL da=DAN de=DEU dv=DIV dz=DZN ee=EWE el=ELL en=ENG eo=NTO es=ESP et=ETI eu=EUQ fa=FAR " +
        "ff=FUL fi=FIN fj=FJI fo=FOS fr=FRA fy=FRI ga=IRI gag=GAG gd=GAE gl=GAL gn=GUA gu=GUJ gv=MNX ha=HAU " +
        "he=IWR hi=HIN ho=HMO hr=HRV ht=HAI hu=HUN hy=HYE0 hz=HER ia=INA id=IND ie=ILE ig=IBO ii=YIM ik=IPK " +
        "in=IND io=IDO is=ISL it=ITA iu=INU iw=IWR ja=JAN ji=JII jv=JAV jw=JAV ka=KAT kg=KON0 ki=KIK kj=KUA " +
        "kk=KAZ kl=GRN km=KHM kn=KAN ko=KOR kr=KNR ks=KSH ku=KUR kv=KOM kw=COR ky=KIR la=LAT lb=LTZ lg=LUG " +
        "li=LIM ln=LIN lo=LAO lt=LTH lu=LUB lv=LVI mg=MLG mh=MAH mi=MRI mk=MKD ml=MAL mn=MNG mo=MOL mr=MAR " +
        "ms=MLY mt=MTS my=BRM na=NAU nb=NOR nd=NDB ne=NEP ng=NDG nl=NLD nn=NYN no=NOR nr=NDB nv=NAV ny=CHI " +
        "oc=OCI oj=OJB om=ORO or=ORI os=OSS pa=PAN pi=PAL pl=PLK ps=PAS pt=PTG qu=QUZ rm=RMS rn=RUN ro=ROM " +
        "ru=RUS rw=RUA sa=SAN sc=SRD sd=SND se=NSM sg=SGO sh=BOS si=SNH sk=SKY sl=SLV sm=SMO sn=SNA0 so=SML " +
        "sq=SQI sr=SRB ss=SWZ st=SOT su=SUN sv=SVE sw=SWK syr=SYR ta=TAM te=TEL tg=TAJ th=THA ti=TGY tk=TKM " +
        "tl=TGL tn=TNA to=TGN tr=TRK ts=TSG tt=TAT tw=TWI ty=THT ug=UYG uk=UKR ur=URD uz=UZB ve=VEN vi=VIT " +
        "vo=VOL wa=WLN wo=WLF xh=XHS yi=JII yo=YBA za=ZHA zu=ZUL"
    ),
    (pair): readonly [string, string] => {
      const [language, tag = ""] = Str.split("=")(pair)
      return [language, tag]
    }
  )
)

const languageTag = (language: string | undefined): string | undefined => {
  if (language === undefined) return undefined
  const parts = Str.split("-")(Str.toLowerCase(language))
  const main = parts[0]
  if (main === "zh") {
    return Arr.contains(parts, "hk") || Arr.contains(parts, "mo")
      ? "ZHH "
      : Arr.contains(parts, "hant") || Arr.contains(parts, "tw")
      ? "ZHT "
      : "ZHS "
  }
  return Str.padEnd(4, " ")(languageTags.get(main) ?? Str.toUpperCase(main))
}

const scripts: ReadonlyArray<readonly [matches: RegExp, tags: ReadonlyArray<string>]> = [
  [/\p{Script=Latin}/u, ["latn"]],
  [/\p{Script=Greek}/u, ["grek"]],
  [/\p{Script=Cyrillic}/u, ["cyrl"]],
  [/\p{Script=Han}/u, ["hani"]],
  [/\p{Script=Hiragana}|\p{Script=Katakana}/u, ["kana"]],
  [/\p{Script=Hangul}/u, ["hang"]],
  [/\p{Script=Bopomofo}/u, ["bopo"]],
  [/\p{Script=Armenian}/u, ["armn"]],
  [/\p{Script=Georgian}/u, ["geor"]],
  [/\p{Script=Cherokee}/u, ["cher"]],
  [/\p{Script=Ethiopic}/u, ["ethi"]],
  [/\p{Script=Coptic}/u, ["copt"]],
  [/\p{Script=Hebrew}/u, ["hebr"]],
  [/\p{Script=Arabic}/u, ["arab"]],
  [/\p{Script=Thai}/u, ["thai"]],
  [/\p{Script=Syriac}/u, ["syrc"]],
  [/\p{Script=Thaana}/u, ["thaa"]],
  [/\p{Script=Nko}/u, ["nko "]],
  [/\p{Script=Mandaic}/u, ["mand"]],
  [/\p{Script=Samaritan}/u, ["samr"]],
  [/\p{Script=Adlam}/u, ["adlm"]],
  [/\p{Script=Hanifi_Rohingya}/u, ["rohg"]],
  [/\p{Script=Manichaean}/u, ["mani"]],
  [/\p{Script=Psalter_Pahlavi}/u, ["phlp"]],
  [/\p{Script=Sogdian}/u, ["sogd"]],
  [/\p{Script=Old_Uyghur}/u, ["ougr"]],
  [/\p{Script=Chorasmian}/u, ["chrs"]],
  [/\p{Script=Mongolian}/u, ["mong"]],
  [/\p{Script=Phags_Pa}/u, ["phag"]]
]

/** Scripts whose letters join, by their tags. */
const joining: ReadonlySet<string> = new Set([
  "arab",
  "syrc",
  "nko ",
  "mand",
  "adlm",
  "rohg",
  "mani",
  "phlp",
  "sogd",
  "ougr",
  "chrs",
  "mong",
  "phag"
])

const anyScript = /[^\p{Script=Common}\p{Script=Inherited}\p{Script=Unknown}]/u
const otherScript: ReadonlyArray<string> = []

const scriptOf = (char: string): ReadonlyArray<string> | undefined => {
  if (char < "\u0080") return (char >= "a" && char <= "z") || (char >= "A" && char <= "Z") ? scripts[0]![1] : undefined
  if (!anyScript.test(char)) return undefined
  for (const [matches, tags] of scripts) if (matches.test(char)) return tags
  return otherScript
}

// Characters without a look of their own: joiners, direction marks, break hints, variation selectors
const ignorable: ReadonlyArray<readonly [first: number, last: number]> = [
  [0xad, 0xad],
  [0x34f, 0x34f],
  [0x61c, 0x61c],
  [0x115f, 0x1160],
  [0x17b4, 0x17b5],
  [0x180b, 0x180f],
  [0x200b, 0x200f],
  [0x202a, 0x202e],
  [0x2060, 0x206f],
  [0x3164, 0x3164],
  [0xfe00, 0xfe0f],
  [0xfeff, 0xfeff],
  [0xffa0, 0xffa0],
  [0x1bca0, 0x1bca3],
  [0x1d173, 0x1d17a],
  [0xe0000, 0xe0fff]
]
const isIgnorable = (char: string): boolean => {
  if (char < "\u00ad") return false
  const code = codeOf(char)
  return Arr.some(ignorable, ([minimum, maximum]) => Num.between(code, { minimum, maximum }))
}

// Marks that take no room, unlike the vowel signs of Indian scripts
const nonspacing = /^\p{Mn}$/u
const takesNoRoom = (char: string): boolean => char >= "\u0300" && nonspacing.test(char)

interface Character {
  readonly code: number
  /** The script, or `undefined` for a character that goes with any. */
  readonly script: ReadonlyArray<string> | undefined
  readonly isIgnorable: boolean
  readonly isSmall: boolean
}

const characterOf = rememberByCharacter((char): Character => ({
  code: codeOf(char),
  script: scriptOf(char),
  isIgnorable: isIgnorable(char),
  isSmall: takesNoRoom(char)
}))

/** The width of the spaces a font may leave out, as a part of the em. */
const spaceWidths: ReadonlyMap<string, number> = new Map([
  ["\u2000", 1 / 2],
  ["\u2001", 1],
  ["\u2002", 1 / 2],
  ["\u2003", 1],
  ["\u2004", 1 / 3],
  ["\u2005", 1 / 4],
  ["\u2006", 1 / 6],
  ["\u2009", 1 / 5],
  ["\u200a", 1 / 16],
  ["\u205f", 4 / 18],
  ["\u3000", 1]
])

/** Glyphs with the advances of spaces that the font has no glyph for. */
type Spaces = Map<LayoutGlyph, number>

const pick = (
  font: ParsedFont,
  items: ReadonlyArray<Ordered>,
  forms: ReadonlyArray<string | undefined> | undefined,
  turned: ReadonlySet<string>,
  spaces: Spaces
): Array<LayoutGlyph> => {
  const { cmap, unitsPerEm } = font
  const out: Array<LayoutGlyph> = []
  for (let i = 0; i < items.length; i++) {
    const { char, order } = items[i]!
    if (char === graphemeJoiner) continue
    if (char === nonJoiner || char === joiner) {
      const id = cmap.get(char === joiner ? 0x200d : 0x200c) ?? cmap.get(0x20) ?? 0
      out.push(makeGlyph(id, "", false, undefined, char === joiner ? 2 : 1, forms?.[i]))
      continue
    }
    const { code, isSmall } = characterOf(char)
    const place = isMark(char) ? isSmall ? markPlace(char, order) : order : undefined
    const glyphOf = (id: number) => makeGlyph(id, char, isSmall, place, 0, forms?.[i], turned.has(char))
    const id = cmap.get(code)
    if (id !== undefined) {
      out.push(glyphOf(id))
      continue
    }
    const space = cmap.get(0x20)
    const width = spaceWidths.get(char)
    const like = char === "\u2011" || char === "\u2010"
      ? cmap.get(0x2010) ?? cmap.get(0x2d)
      : char === "\u00a0" || char === "\u202f" || char === "\u2007" || char === "\u2008" || width !== undefined
      ? space
      : undefined
    const advanceLike = char === "\u2007" ? cmap.get(0x30) : char === "\u2008" ? cmap.get(0x2e) : undefined
    const advance = like === undefined
      ? undefined
      : width !== undefined
      ? Math.round(width * unitsPerEm)
      : advanceLike !== undefined
      ? font.advanceWidths[advanceLike]
      : char === "\u202f"
      ? Math.trunc((font.advanceWidths[like] ?? 0) / 2)
      : undefined
    const glyph = glyphOf(like ?? 0)
    if (advance !== undefined) spaces.set(glyph, advance)
    out.push(glyph)
  }
  return out
}

const nonJoiner = "\u200c"
const joiner = "\u200d"
const graphemeJoiner = "\u034f"
const steering = new Set([nonJoiner, joiner, graphemeJoiner])

const letter = /\p{L}/u
const digit = /\p{Nd}/u
const isLetter = (char: string): boolean => letter.test(char)
const isDigit = (char: string): boolean => digit.test(char)
// Every character that can make text run from right to left, and some around them
const rightToLeftText =
  /[\u0590-\u08ff\u200f\u202b\u202e\u2067\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u
const rightToLeftScripts: ReadonlySet<string> = new Set([
  "arab",
  "hebr",
  "syrc",
  "thaa",
  "nko ",
  "mand",
  "samr",
  "adlm",
  "rohg",
  "mani",
  "phlp",
  "sogd",
  "ougr",
  "chrs"
])

/** Turns a run around, keeping marks after their letters. */
const reversed = (chars: ReadonlyArray<string>): ReadonlyArray<string> => {
  const clusters: Array<Array<string>> = []
  for (const char of chars) {
    if (clusters.length > 0 && (isMark(char) || char === joiner)) clusters[clusters.length - 1]!.push(char)
    else clusters.push([char])
  }
  return Arr.flatten(clusters.reverse())
}

interface Run {
  readonly chars: ReadonlyArray<string>
  readonly scripts: ReadonlyArray<string>
  readonly rightToLeft: boolean
}

/** Lays out a run of one script and direction; its glyphs come from left to right. */
const shapeRun = (font: ParsedFont, run: Run, planner: Planner): Array<LayoutGlyph> => {
  const { scripts } = run
  const script = scripts[0] ?? ""
  // Scripts are laid out in their own direction, and turned around when the line asks for the other
  const own = rightToLeftScripts.has(script) && (Arr.some(run.chars, isLetter) || !Arr.some(run.chars, isDigit))
  const chars = own === run.rightToLeft ? run.chars : reversed(run.chars)
  const joins = joining.has(script)
  const isHebrew = script === "hebr"
  const layoutRun = planner(scripts, own, run.rightToLeft)
  const { cmap, layout } = font
  const has = (char: string): boolean => cmap.has(characterOf(char).code)
  const turned = new Set<string>()
  const faced = run.rightToLeft
    ? Arr.map(chars, (char) => {
      const other = mirrored(char)
      if (other === char || !has(other)) return char
      turned.add(other)
      return other
    })
    : chars
  const items = normalizeFor(faced, {
    has,
    reorder: isHebrew ? reorderHebrewMarks : joins ? reorderArabicMarks : undefined,
    join: isHebrew && !layout.hasMarks(layoutRun) ? joinHebrew : undefined
  })
  const spaces: Spaces = new Map()
  let glyphs = pick(font, items, joins ? formsOf(items) : undefined, turned, spaces)
  layout.substitute(glyphs, layoutRun)
  if (script === "arab" && !layout.hasForms(layoutRun)) useArabicForms(font.cmap, glyphs, layoutRun)
  if (Arr.some(glyphs, (glyph) => glyph.joiner !== 0)) glyphs = Arr.filter(glyphs, (glyph) => glyph.joiner === 0)
  for (const glyph of glyphs) glyph.xAdvance = spaces.get(glyph) ?? font.advanceWidths[glyph.id] ?? 0
  layout.position(glyphs, layoutRun)
  if (!layout.placesMarks(layoutRun)) placeMarks(font, glyphs, own)
  return own ? glyphs.reverse() : glyphs
}

/** Splits a line into runs of one script and direction, in the order they are read. */
const runsOf = (
  line: string,
  direction: "ltr" | "rtl" | undefined
): { readonly runs: ReadonlyArray<Run>; readonly levels: ReadonlyArray<number> } => {
  const all = Array.from(line)
  const mixed = direction === "rtl" || rightToLeftText.test(line)
  const levels = mixed
    ? lineLevels(
      resolveBidi(Arr.map(all, bidiClass), all, direction === undefined ? undefined : direction === "rtl" ? 1 : 0),
      0,
      all.length
    )
    : undefined
  const kept: Array<{ readonly char: string; readonly level: number; script: ReadonlyArray<string> | undefined }> = []
  for (let i = 0; i < all.length; i++) {
    const char = all[i]!
    const { isIgnorable, script } = characterOf(char)
    if (isIgnorable && !steering.has(char)) continue
    kept.push({ char, level: levels?.[i] ?? 0, script })
  }
  // Spaces, digits and punctuation go with the script before them, or after them at the start
  let script = Arr.findFirst(kept, (item) => item.script !== undefined).pipe(
    Option.match({ onNone: () => otherScript, onSome: (item) => item.script ?? otherScript })
  )
  const runs: Array<Run> = []
  const runLevels: Array<number> = []
  let chars: Array<string> = []
  let previous: readonly [level: number, script: ReadonlyArray<string>] | undefined
  for (const item of kept) {
    script = item.script ?? script
    if (previous === undefined || previous[0] !== item.level || previous[1] !== script) {
      chars = []
      runs.push({ chars, scripts: script, rightToLeft: (item.level & 1) === 1 })
      runLevels.push(item.level)
      previous = [item.level, script]
    }
    chars.push(item.char)
  }
  return { runs, levels: runLevels }
}

/** The glyphs that show one line of text, from left to right. */
export const shapeText = (font: ParsedFont, text: string, options?: ShapeOptions): ReadonlyArray<ShapedGlyph> => {
  const { levels, runs } = runsOf(text, options?.direction)
  const planner = plannerOf(options)
  const out: Array<ShapedGlyph> = []
  for (const at of visualOrder(levels)) {
    for (const { id, text, xAdvance, xOffset, yOffset } of shapeRun(font, runs[at]!, planner)) {
      out.push({ id, text, xAdvance, xOffset, yOffset })
    }
  }
  return out
}
