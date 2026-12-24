/**
 * What the shaper of a script can change about how a run is shaped, and the plan for a run.
 *
 * @internal
 */
import type { AatPlan } from "./aat.ts"
import type { Direction, GlyphBuffer } from "./buffer.ts"
import type { Parts } from "./characters.ts"
import type { FeatureMap, FeatureMapBuilder } from "./featureMap.ts"
import type { ShapingFont } from "./font.ts"

/** A feature to turn on or off, for the characters with clusters from `start` up to `end`. */
export interface FeatureSetting {
  readonly tag: string
  readonly value: number
  readonly start?: number | undefined
  readonly end?: number | undefined
}

export const isGlobal = ({ end = Infinity, start = 0 }: FeatureSetting): boolean => start === 0 && end === Infinity

/**
 * How the characters of a run are taken apart and put together: not at all, only taken apart,
 * put together where the font has the whole, or that but always taken apart first.
 */
export type Normalization = "none" | "decomposed" | "composed" | "reconstructed"

export interface Shaper {
  readonly collect?: ((map: FeatureMapBuilder) => void) | undefined
  readonly override?: ((map: FeatureMapBuilder) => void) | undefined
  readonly preprocess?: ((plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer) => void) | undefined
  readonly postprocess?: ((plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer) => void) | undefined
  readonly normalization: Normalization
  readonly takeApart?: ((plan: ShapePlan, font: ShapingFont, code: number) => Parts | undefined) | undefined
  readonly putTogether?: ((plan: ShapePlan, first: number, second: number) => number | undefined) | undefined
  readonly setMasks?: ((plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer) => void) | undefined
  /** The script whose rules in `GPOS` are any good for this one. */
  readonly positionScript?: string | undefined
  readonly reorderMarks?: ((plan: ShapePlan, buffer: GlyphBuffer, start: number, end: number) => void) | undefined
  /** Whether marks lose their width, before or after glyphs are positioned. */
  readonly zeroMarks: "never" | "early" | "late"
  readonly fallbackPosition: boolean
}

export interface ShapePlan {
  readonly direction: Direction
  readonly script: string | undefined
  readonly language: string | undefined
  readonly shaper: Shaper
  readonly map: FeatureMap
  readonly aat: AatPlan
  /** The bits of features set for the whole run. */
  readonly userMask: number
  readonly fractionMask: number
  readonly numeratorMask: number
  readonly denominatorMask: number
  readonly hasFractions: boolean
  readonly mirrorMask: number
  readonly kernMask: number
  readonly requestedKerning: boolean
  readonly hasVertical: boolean
  readonly hasMarkPositions: boolean
  readonly zeroMarks: boolean
  readonly fallbackClasses: boolean
  readonly fallbackMarks: boolean
  readonly adjustZeroedMarks: boolean
  readonly applyGpos: boolean
  readonly applyMorx: boolean
  readonly applyKerx: boolean
  readonly applyKern: boolean
  readonly applyTrak: boolean
}

/** Keeps what a shaper works out for a plan with the plan. */
export const perPlan = <A>(create: (plan: ShapePlan, font: ShapingFont) => A) => {
  const known = new WeakMap<ShapePlan, { readonly value: A }>()
  return (plan: ShapePlan, font: ShapingFont): A => {
    const own = known.get(plan)
    if (own !== undefined) return own.value
    const value = create(plan, font)
    known.set(plan, { value })
    return value
  }
}
