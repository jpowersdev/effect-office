/**
 * Measures the glyphs of `CFF ` and `CFF2` fonts, which do not say how large they are.
 *
 * @internal
 */
import { applyX, applyY, cubicTo, lineTo, type Matrix, moveTo, type Path } from "../render/geometry.ts"
import { readCff, readCff2 } from "../render/outlines.ts"
import type { Bytes } from "./tables.ts"
import { type Place, readRegions } from "./variations.ts"

/** The box around the ink of a glyph in font units. */
export interface Box {
  readonly xMin: number
  readonly yMin: number
  readonly xMax: number
  readonly yMax: number
}

export const emptyBox: Box = { xMin: 0, yMin: 0, xMax: 0, yMax: 0 }

/** As in HarfBuzz, the points that only bend curves count, and moves that draw nothing do not. */
const boxAround = (path: Path, matrix: Matrix): Box => {
  const { commands, points } = path
  let [xMin, yMin, xMax, yMax] = [Infinity, Infinity, -Infinity, -Infinity]
  let at = 0
  for (const [i, command] of commands.entries()) {
    const count = command === cubicTo ? 3 : command === lineTo || command === moveTo ? 1 : 0
    const next = commands[i + 1]
    const draws = command !== moveTo || next === lineTo || next === cubicTo
    for (let k = 0; k < count; k++, at += 2) {
      if (!draws) continue
      const x = applyX(matrix, points[at]!, points[at + 1]!)
      const y = applyY(matrix, points[at]!, points[at + 1]!)
      xMin = Math.min(xMin, x)
      yMin = Math.min(yMin, y)
      xMax = Math.max(xMax, x)
      yMax = Math.max(yMax, y)
    }
  }
  return xMin <= xMax && yMin <= yMax ? { xMin, yMin, xMax, yMax } : emptyBox
}

/** From the units a font draws in to those it measures in, which are nearly always the same. */
const toUnits = (matrix: Matrix, unitsPerEm: number): Matrix => {
  const unit = (value: number): number => {
    const scaled = value * unitsPerEm
    const whole = Math.round(scaled)
    return Math.abs(scaled - whole) < 1e-4 ? whole : scaled
  }
  return [
    unit(matrix[0]),
    unit(matrix[1]),
    unit(matrix[2]),
    unit(matrix[3]),
    unit(matrix[4]),
    unit(matrix[5])
  ]
}

/** Finds the box of each glyph at a place, or `undefined` for one the font does not have. */
export const charstringBoxes = (
  tables: ReadonlyMap<string, Bytes>,
  unitsPerEm: number,
  place: Place | undefined
): (glyph: number) => Box | undefined => {
  const cff2 = tables.get("CFF2")
  const varying = cff2 === undefined ? undefined : readCff2(cff2)
  if (cff2 !== undefined && varying !== undefined) {
    const { matrix, outline, store } = varying
    const { partsOf } = store === undefined ? { partsOf: () => [] } : readRegions(cff2, store, place ?? [])
    const units = toUnits(matrix, unitsPerEm)
    return (glyph) => {
      const path = outline(glyph, partsOf)
      return path === undefined ? undefined : boxAround(path, units)
    }
  }
  const cff = tables.get("CFF ")
  const font = cff === undefined ? undefined : readCff(cff)
  if (font === undefined) return () => undefined
  const units = toUnits(font.matrix, unitsPerEm)
  return (glyph) => glyph < font.glyphCount ? boxAround(font.outline(glyph), units) : undefined
}
