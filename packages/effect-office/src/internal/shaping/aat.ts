/**
 * Shapes with the tables of Apple's fonts.
 *
 * @internal
 */
import type { GlyphBuffer } from "./buffer.ts"
import type { ShapingFont } from "./font.ts"
import type { FeatureSetting, ShapePlan } from "./shaper.ts"

export interface AatPlan {
  readonly todo?: undefined
}
export const aatTables = (_font: ShapingFont) => ({
  hasMorx: false,
  hasKerx: false,
  hasKern: false,
  hasMachineKern: false,
  hasCrossKern: false,
  hasTrak: false
})
export const planAat = (_font: ShapingFont, _language: string | undefined, _features: ReadonlyArray<FeatureSetting>): AatPlan => ({})
export const substituteAat = (
  _plan: ShapePlan,
  _font: ShapingFont,
  _buffer: GlyphBuffer,
  _features: ReadonlyArray<FeatureSetting>
): void => {}
export const removeDeleted = (_buffer: GlyphBuffer): void => {}
export const positionKerx = (_plan: ShapePlan, _font: ShapingFont, _buffer: GlyphBuffer): void => {}
export const positionKern = (_plan: ShapePlan, _font: ShapingFont, _buffer: GlyphBuffer): void => {}
export const track = (
  _plan: ShapePlan,
  _font: ShapingFont,
  _buffer: GlyphBuffer,
  _pointSize: number | undefined
): void => {}
