/**
 * The tags that fonts keep scripts and languages under.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { languageTags } from "./languageData.ts"

const newTags: ReadonlyMap<string, string> = new Map([
  ["Beng", "bng2"],
  ["Deva", "dev2"],
  ["Gujr", "gjr2"],
  ["Guru", "gur2"],
  ["Knda", "knd2"],
  ["Mlym", "mlm2"],
  ["Orya", "ory2"],
  ["Taml", "tml2"],
  ["Telu", "tel2"],
  ["Mymr", "mym2"]
])

const oldTags: ReadonlyMap<string, string> = new Map([
  ["Zmth", "math"],
  ["Hira", "kana"],
  ["Laoo", "lao "],
  ["Yiii", "yi  "],
  ["Nkoo", "nko "],
  ["Vaii", "vai "]
])

const scriptTags = (script: string | undefined): ReadonlyArray<string> => {
  if (script === undefined) return []
  const old = oldTags.get(script) ?? Str.toLowerCase(script)
  const own = newTags.get(script)
  return own === undefined ? [old] : own === "mym2" ? [own, old] : [`${Str.slice(0, 3)(own)}3`, own, old]
}

let tagsByLanguage: ReadonlyMap<string, ReadonlyArray<string>> | undefined
const readLanguages = (): ReadonlyMap<string, ReadonlyArray<string>> => {
  const languages = new Map<string, ReadonlyArray<string>>()
  for (const entry of Str.split(" ")(languageTags)) {
    const [names, codes = ""] = Str.split("=")(entry)
    const tags = names === "-" ? [] : Arr.map(Str.split("/")(names), Str.padEnd(4, " "))
    for (const code of Str.split(",")(codes)) {
      languages.set(code, names === "*" ? [`${Str.toUpperCase(code)} `] : tags)
    }
  }
  return languages
}

/** Whether a language has a part after its first, whole or up to its end. */
const hasPart = (language: string, part: string): boolean => Str.includes(`-${part}-`)(`${language}-`)
const startsWith = (language: string, start: string): boolean => Str.startsWith(`${start}-`)(`${language}-`)

const variants: ReadonlyArray<readonly [part: string, tag: string]> = [
  ["fonnapa", "APPH"],
  ["polyton", "PGR "],
  ["arevmda", "HYE "],
  ["provenc", "PRO "],
  ["fonipa", "IPPH"],
  ["fonupa", "UPPH"],
  ["geok", "KGE "],
  ["syre", "SYRE"],
  ["syrj", "SYRJ"],
  ["syrn", "SYRN"]
]
const whole: ReadonlyMap<string, ReadonlyArray<string>> = new Map([
  ["art-lojban", ["JBO "]],
  ["i-navajo", ["NAV ", "ATH "]],
  ["i-hak", ["ZHS "]],
  ["i-lux", ["LTZ "]],
  ["no-bok", ["NOR "]],
  ["no-nyn", ["NYN "]],
  ["zh-min-nan", ["ZHS "]],
  ["zh-min", ["ZHS "]]
])
const chinese: ReadonlySet<string> = new Set(
  Str.split(" ")("zh cdo cjy cmn cnp cpx csp czh czo gan hak hnm hsn luh lzh mnp nan sjc wuu yue")
)

const complexTags = (language: string): ReadonlyArray<string> | undefined => {
  for (const [part, tag] of variants) if (hasPart(language, part)) return [tag]
  const own = whole.get(language)
  if (own !== undefined) return own
  const code = Str.split("-")(language)[0]
  if (code === "ga" && startsWith(language, "ga-latg")) return ["IRT "]
  if (code === "mnw" && hasPart(language, "th")) return ["MONT"]
  if (code === "ro" && hasPart(language, "md")) return ["MOL ", "ROM "]
  if (!chinese.has(code)) return undefined
  if (startsWith(language, `${code}-hans`)) return ["ZHS "]
  // Literary Chinese and Cantonese are written in one way unless told otherwise
  if (code === "lzh" || code === "yue") return undefined
  if (startsWith(language, `${code}-hant-hk`)) return ["ZHH "]
  if (startsWith(language, `${code}-hant-mo`)) return ["ZHTM", "ZHH "]
  if (startsWith(language, `${code}-hant`)) return ["ZHT "]
  if (hasPart(language, "hk")) return ["ZHH "]
  if (hasPart(language, "mo")) return ["ZHTM", "ZHH "]
  return hasPart(language, "tw") ? ["ZHT "] : undefined
}

const tagsOfLanguage = (language: string): ReadonlyArray<string> => {
  const complex = complexTags(language)
  if (complex !== undefined) return complex
  const [first, second] = Str.split("-")(language)
  // A code of three letters after the first stands for the language itself
  const code = second !== undefined && /^[a-z]..$/.test(second) ? second : first
  tagsByLanguage ??= readLanguages()
  const own = tagsByLanguage.get(code)
  return own ?? (language.length === 3 ? [`${Str.toUpperCase(language)} `] : [])
}

const privateTag = (part: string, name: string, change: (tag: string) => string): string | undefined => {
  const at = Str.indexOf(name)(part)
  if (Option.isNone(at)) return undefined
  const rest = Str.slice(at.value + name.length)(part)
  let tag: string
  if (Str.startsWith("-")(rest)) {
    const hex = Str.slice(1, 9)(rest)
    if (!/^[0-9a-f]{8}$/.test(hex)) return undefined
    tag = Arr.join(Arr.map([0, 2, 4, 6], (i) => String.fromCharCode(Number.parseInt(Str.slice(i, i + 2)(hex), 16))), "")
  } else {
    const own = /^[a-z0-9]{1,4}/.exec(rest)?.[0]
    if (own === undefined) return undefined
    tag = Str.padEnd(4, " ")(change(own))
  }
  return Str.toUpperCase(tag) === "DFLT" ? (tag === "DFLT" ? "dflt" : "DFLT") : tag
}

export interface RunTags {
  readonly scripts: ReadonlyArray<string>
  readonly languages: ReadonlyArray<string>
}

/** The tags to look for, best first. A language may name them itself in a private part. */
export const tagsFor = (script: string | undefined, language: string | undefined): RunTags => {
  if (language === undefined || language === "") return { scripts: scriptTags(script), languages: [] }
  const name = Str.replaceAll("_", "-")(Str.toLowerCase(language))
  // What follows a part `x` is a private note
  const [, known = "", part = ""] = /^(.*?)(?:(?:^|-)(x-.*))?$/s.exec(name) ?? []
  // What follows a single letter is an extension and says nothing of the language
  const extension = /-[a-z0-9]-/.exec(Str.slice(1)(known))
  const prefix = extension === null ? known : Str.slice(0, extension.index + 1)(known)
  const ownScript = privateTag(part, "-hbsc", Str.toLowerCase)
  const ownLanguage = privateTag(part, "-hbot", Str.toUpperCase)
  return {
    scripts: ownScript === undefined ? scriptTags(script) : [ownScript],
    languages: ownLanguage !== undefined ? [ownLanguage] : prefix === "" ? [] : tagsOfLanguage(prefix)
  }
}
