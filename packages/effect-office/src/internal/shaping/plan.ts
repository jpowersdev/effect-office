/**
 * Plans how to shape runs with the same font, direction, script, language and features.
 *
 * @internal
 */
import * as Str from "effect/String"
import { aatTables, planAat } from "./aat.ts"
import { type Direction, isHorizontal } from "./buffer.ts"
import { featureFlags as flags, FeatureMapBuilder, maxFeatureValue, positions, substitutions } from "./featureMap.ts"
import type { ShapingFont } from "./font.ts"
import { type FeatureSetting, isGlobal, type ShapePlan, type Shaper } from "./shaper.ts"
import { arabicShaper } from "./shapers/arabic.ts"
import { hangulShaper } from "./shapers/hangul.ts"
import { hebrewShaper } from "./shapers/hebrew.ts"
import { indicShaper } from "./shapers/indic.ts"
import { khmerShaper } from "./shapers/khmer.ts"
import { myanmarShaper, zawgyiShaper } from "./shapers/myanmar.ts"
import { thaiShaper } from "./shapers/thai.ts"
import { universalShaper } from "./shapers/universal.ts"

const defaultShaper: Shaper = { normalization: "composed", zeroMarks: "late", fallbackPosition: true }
/** Leaves to the tables of Apple what the shaper of the script would do. */
const plainShaper: Shaper = { normalization: "composed", zeroMarks: "never", fallbackPosition: false }

const indicScripts: ReadonlySet<string> = new Set(Str.split(" ")("Beng Deva Gujr Guru Knda Mlym Orya Taml Telu"))
const universalScripts: ReadonlySet<string> = new Set(
  Str.split(" ")(
    "Tibt Mong Sinh Buhd Hano Tglg Tagb Limb Tale Bugi Khar Sylo Tfng Bali Nkoo Phag Cham Kali Lepc Rjng Saur Sund " +
      "Egyp Java Kthi Mtei Lana Tavt Batk Brah Mand Cakm Plrd Shrd Takr Dupl Gran Khoj Sind Mahj Mani Modi Hmng Phlp " +
      "Sidd Tirh Ahom Mult Adlm Bhks Marc Newa Gonm Soyo Zanb Dogr Gong Rohg Maka Medf Sogo Sogd Elym Nand Hmnp Wcho " +
      "Chrs Diak Kits Yezi Cpmn Ougr Tnsa Toto Vith Kawi Nagm Gara Gukh Krai Onao Sunu Todr Tutg Berf Sidt Tayo Tols " +
      "Jurc Pcun Seal"
  )
)

/** The shaper for a script, given the script that the rules of the font are for. */
const shaperFor = (script: string | undefined, direction: Direction, chosen: string | undefined): Shaper => {
  const isPlain = chosen === "DFLT" || chosen === "latn"
  switch (script) {
    case undefined:
      return defaultShaper
    case "Arab":
      return isHorizontal(direction) ? arabicShaper : defaultShaper
    case "Syrc":
      return isHorizontal(direction) && chosen !== "DFLT" ? arabicShaper : defaultShaper
    case "Thai":
    case "Laoo":
      return thaiShaper
    case "Hang":
      return hangulShaper
    case "Hebr":
      return hebrewShaper
    case "Khmr":
      return khmerShaper
    case "Mymr":
      return isPlain || chosen === "mymr" ? defaultShaper : myanmarShaper
    case "Qaag":
      return zawgyiShaper
  }
  if (isPlain) return defaultShaper
  if (indicScripts.has(script)) return chosen?.[3] === "3" ? universalShaper : indicShaper
  return universalScripts.has(script) ? universalShaper : defaultShaper
}

const commonFeatures: ReadonlyArray<readonly [tag: string, flags: number]> = [
  ["abvm", 0],
  ["blwm", 0],
  ["ccmp", 0],
  ["locl", 0],
  ["mark", flags.manualJoiners],
  ["mkmk", flags.manualJoiners],
  ["rlig", 0]
]
const horizontalFeatures: ReadonlyArray<readonly [tag: string, flags: number]> = [
  ["calt", 0],
  ["clig", 0],
  ["curs", 0],
  ["dist", 0],
  ["kern", flags.hasFallback],
  ["liga", 0],
  ["rclt", 0]
]

/** The value of a feature in the masks of glyphs. One too large for them turns it off. */
export const valueInMask = ({ value }: FeatureSetting): number => value <= maxFeatureValue ? value : 0

const collect = (map: FeatureMapBuilder, shaper: Shaper, features: ReadonlyArray<FeatureSetting>): void => {
  map.enable("rvrn")
  map.pause()
  if (map.direction === "ltr") {
    map.enable("ltra")
    map.enable("ltrm")
  } else if (map.direction === "rtl") {
    map.enable("rtla")
    map.add("rtlm")
  }
  map.add("frac")
  map.add("numr")
  map.add("dnom")
  map.enable("rand", flags.random, maxFeatureValue)
  map.enable("trak", flags.hasFallback)
  map.enable("Harf")
  map.enable("HARF")
  shaper.collect?.(map)
  map.enable("Buzz")
  map.enable("BUZZ")
  for (const [tag, own] of commonFeatures) map.enable(tag, own)
  if (isHorizontal(map.direction)) { for (const [tag, own] of horizontalFeatures) map.enable(tag, own) }
  else {
    map.enable("vkrn", flags.hasFallback, 0)
    map.enable("vert", flags.globalSearch)
  }
  for (const feature of features) map.add(feature.tag, isGlobal(feature) ? flags.global : 0, valueInMask(feature))
  shaper.override?.(map)
}

export interface PlanOptions {
  readonly direction: Direction
  readonly script: string | undefined
  readonly language: string | undefined
  readonly features: ReadonlyArray<FeatureSetting>
}

export const createPlan = (font: ShapingFont, options: PlanOptions): ShapePlan => {
  const { direction, features, language, script } = options
  const { face } = font
  const horizontal = isHorizontal(direction)
  const aat = aatTables(font)
  const applyMorx = aat.hasMorx && (horizontal || face.gsub === undefined)

  const builder = new FeatureMapBuilder(font, direction, script, language)
  const own = shaperFor(script, direction, builder.scripts[substitutions]?.tag)
  const shaper = applyMorx && own !== defaultShaper ? plainShaper : own
  collect(builder, shaper, features)
  const map = builder.compile()

  let userMask = 0
  for (const feature of features) if (isGlobal(feature)) userMask |= map.maskOf(feature.tag)
  const fraction = map.onMask("frac")
  const numerator = map.onMask("numr")
  const denominator = map.onMask("dnom")
  const fractionMask = fraction & ~userMask
  const numeratorMask = numerator & ~userMask
  const denominatorMask = denominator & ~userMask

  const kernTag = horizontal ? "kern" : "vkrn"
  const kernMask = map.maskOf(kernTag)
  const hasGposKern = map.indexOf(positions, kernTag) !== undefined || builder.required(positions)?.tag === kernTag

  const hasGsub = !applyMorx && face.gsub !== undefined
  const hasGpos = face.gpos !== undefined &&
    (shaper.positionScript === undefined || shaper.positionScript === map.scripts[positions]?.tag)
  let applyGpos = hasGpos
  let applyKerx = false
  if (aat.hasKerx && !(hasGsub && hasGpos)) {
    applyKerx = true
    applyGpos = false
  }
  const needsKerning = !hasGposKern || !applyGpos
  if (needsKerning && aat.hasKerx) applyKerx = true
  const applyKern = needsKerning && !applyKerx && aat.hasKern && own.fallbackPosition
  const adjust = !applyGpos && !applyKerx && (!applyKern || !aat.hasCrossKern)
  return {
    direction,
    script,
    language,
    shaper,
    map,
    aat: applyMorx ? planAat(face, language, []) : [],
    userMask,
    fractionMask,
    numeratorMask,
    denominatorMask,
    hasFractions: (fraction !== 0 || (numerator !== 0 && denominator !== 0)) &&
      (fractionMask | numeratorMask | denominatorMask) !== 0,
    mirrorMask: map.onMask("rtlm"),
    kernMask,
    requestedKerning: kernMask !== 0,
    hasVertical: !horizontal && (map.onMask("vert") !== 0 || face.gsub?.featureIndex("vert") !== undefined ||
      face.gpos?.featureIndex("vert") !== undefined),
    hasMarkPositions: applyGpos && builder.has("mark"),
    zeroMarks: own.zeroMarks !== "never" && (!applyKerx || applyGpos) && (!applyKern || !aat.hasMachineKern),
    fallbackClasses: !font.definitions.hasClasses,
    fallbackMarks: adjust && own.fallbackPosition,
    adjustZeroedMarks: adjust && !applyMorx,
    applyGpos,
    applyMorx,
    applyKerx,
    applyKern,
    applyTrak: aat.hasTrak
  }
}

const maxPlans = 64
const plans = new WeakMap<ShapingFont, Map<string, ShapePlan>>()

/** The plan for a run, from before if there was one like it. */
export const planFor = (font: ShapingFont, options: PlanOptions): ShapePlan => {
  let own = plans.get(font)
  if (own === undefined) plans.set(font, own = new Map())
  let key = `${options.direction} ${options.script ?? ""} ${options.language ?? ""}`
  for (const feature of options.features) {
    key += ` ${feature.tag}${isGlobal(feature) ? "=" : "~"}${feature.value}`
  }
  const known = own.get(key)
  if (known !== undefined) return known
  const plan = createPlan(font, options)
  if (own.size >= maxPlans) own.clear()
  own.set(key, plan)
  return plan
}
