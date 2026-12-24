/**
 * Shapes with the tables of Apple's fonts, and with `kern`.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { type AatPlan, planAat } from "./apple/features.ts"
import { morph } from "./apple/morph.ts"
import { appleTables } from "./apple/tables.ts"
import type { GlyphBuffer } from "./buffer.ts"
import type { ShapingFont } from "./font.ts"
import type { FeatureSetting, ShapePlan } from "./shaper.ts"

export { positionKern, positionKerx } from "./apple/kerning.ts"
export { morphResults, removeDeleted } from "./apple/morph.ts"
export { track } from "./apple/tracking.ts"
export { type AatPlan, planAat }

export const aatTables = ({ face }: ShapingFont) => {
  const { kern, kerx, morph } = appleTables(face)
  return {
    hasMorx: morph !== undefined,
    hasKerx: kerx !== undefined,
    hasKern: kern !== undefined,
    hasMachineKern: kern !== undefined && Arr.some(kern, ({ format }) => format === 1),
    hasCrossKern: kern !== undefined && Arr.some(kern, ({ isCross }) => isCross),
    hasTrak: face.tables.has("trak") && face.tables.has("STAT")
  }
}

export const substituteAat = (
  plan: ShapePlan,
  font: ShapingFont,
  buffer: GlyphBuffer,
  features: ReadonlyArray<FeatureSetting>
): void =>
  morph(
    font.face,
    font.definitions,
    buffer,
    features.length === 0 ? plan.aat : planAat(font.face, plan.language, features)
  )
