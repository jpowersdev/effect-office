/**
 * Turns font units into the units a run is laid out in, rounding as HarfBuzz does.
 *
 * @internal
 */
import { saturate } from "./buffer.ts"

const half = 32768

const multiplier = (scale: number, unitsPerEm: number): number => Math.trunc((scale * 65536) / unitsPerEm)

/** Rounds halves up. */
export const roundUp = (value: number): number => Math.floor(value + 0.5)

export interface Extents {
  readonly x: number
  readonly y: number
  readonly width: number
  /** Negative, as it is measured down from the top. */
  readonly height: number
}

export class Scale {
  readonly xWhole: number
  readonly yWhole: number
  readonly xReal: number
  readonly yReal: number
  constructor(x: number, y: number, unitsPerEm: number) {
    this.xWhole = multiplier(x, unitsPerEm)
    this.yWhole = multiplier(y, unitsPerEm)
    this.xReal = Math.fround(x / unitsPerEm)
    this.yReal = Math.fround(y / unitsPerEm)
  }
  x(value: number): number {
    return Math.floor((value * this.xWhole + half) / 65536)
  }
  y(value: number): number {
    return Math.floor((value * this.yWhole + half) / 65536)
  }
  /** As `x`, for a value that is not whole, such as one with a variation applied. */
  xFrom(value: number): number {
    return saturate(roundUp(Math.fround(Math.fround(value) * this.xReal)))
  }
  yFrom(value: number): number {
    return saturate(roundUp(Math.fround(Math.fround(value) * this.yReal)))
  }
  /** Keeps an advance from turning around. */
  clampX(advance: number): number {
    return this.xReal < 0 ? Math.min(advance, 0) : Math.max(advance, 0)
  }
  clampY(advance: number): number {
    return this.yReal < 0 ? Math.min(advance, 0) : Math.max(advance, 0)
  }
  extents({ height, width, x, y }: Extents): Extents {
    const left = Math.fround(x * this.xReal)
    const top = Math.fround(y * this.yReal)
    const right = Math.fround((x + width) * this.xReal)
    const bottom = Math.fround((y + height) * this.yReal)
    const forward = left <= right
    const down = top >= bottom
    const outerX = forward ? Math.floor(left) : Math.ceil(left)
    const outerY = down ? Math.ceil(top) : Math.floor(top)
    return {
      x: outerX,
      y: outerY,
      width: (forward ? Math.ceil(right) : Math.floor(right)) - outerX,
      height: (down ? Math.floor(bottom) : Math.ceil(bottom)) - outerY
    }
  }
}
