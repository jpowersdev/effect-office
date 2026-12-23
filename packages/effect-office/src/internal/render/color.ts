/**
 * PDF colour spaces, converted to the RGB of a screen.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import * as Result from "effect/Result"
import type { OfficeError } from "../../OfficeError.ts"
import { isArray, isDict, isName, isStream, isString, type PdfValue } from "../pdfObjects.ts"
import { decodeStringBytes } from "../pdfObjects.ts"
import type { Loader } from "../pdfText.ts"
import { cmykColors } from "./cmykData.ts"
import { numbersIn, readFunction } from "./functions.ts"
import { clamp } from "./geometry.ts"

/** Red, green and blue from 0 to 255. */
export type Rgb = readonly [r: number, g: number, b: number]

export interface ColorSpace {
  readonly name: string
  readonly components: number
  readonly initial: ReadonlyArray<number>
  /** The lowest and highest value of each component in an image of `bits` per component. */
  readonly range: (bits: number) => ReadonlyArray<number>
  readonly toRgb: (values: ReadonlyArray<number>) => Rgb
  /** The space beneath an uncoloured pattern's. */
  readonly under?: ColorSpace | undefined
}

const unit = (value: number | undefined): number => value === undefined || !(value > 0) ? 0 : value > 1 ? 1 : value

const unitRange = (components: number) => () => Arr.flatten(Arr.makeBy(components, () => [0, 1]))

export const deviceGray: ColorSpace = {
  name: "DeviceGray",
  components: 1,
  initial: [0],
  range: unitRange(1),
  toRgb: ([gray]) => {
    const value = unit(gray) * 255
    return [value, value, value]
  }
}

export const deviceRgb: ColorSpace = {
  name: "DeviceRGB",
  components: 3,
  initial: [0, 0, 0],
  range: unitRange(3),
  toRgb: ([r, g, b]) => [unit(r) * 255, unit(g) * 255, unit(b) * 255]
}

let inks: Uint8Array | undefined

const cmykToRgb = (c: number, m: number, y: number, k: number): Rgb => {
  inks ??= Result.getOrElse(Base64.decode(cmykColors), () => new Uint8Array(1875))
  const table = inks
  const steps = 4
  const ci = Math.min(steps - 1, Math.floor(c * steps))
  const mi = Math.min(steps - 1, Math.floor(m * steps))
  const yi = Math.min(steps - 1, Math.floor(y * steps))
  const ki = Math.min(steps - 1, Math.floor(k * steps))
  const cf = c * steps - ci
  const mf = m * steps - mi
  const yf = y * steps - yi
  const kf = k * steps - ki
  let r = 0
  let g = 0
  let b = 0
  for (let corner = 0; corner < 16; corner++) {
    const cu = corner & 1
    const mu = (corner >> 1) & 1
    const yu = (corner >> 2) & 1
    const ku = corner >> 3
    const weight = (cu === 1 ? cf : 1 - cf) * (mu === 1 ? mf : 1 - mf) * (yu === 1 ? yf : 1 - yf) *
      (ku === 1 ? kf : 1 - kf)
    if (weight === 0) continue
    const at = ((((ci + cu) * 5 + mi + mu) * 5 + yi + yu) * 5 + ki + ku) * 3
    r += weight * table[at]!
    g += weight * table[at + 1]!
    b += weight * table[at + 2]!
  }
  return [r, g, b]
}

export const deviceCmyk: ColorSpace = {
  name: "DeviceCMYK",
  components: 4,
  initial: [0, 0, 0, 1],
  range: unitRange(4),
  toRgb: ([c, m, y, k]) => cmykToRgb(unit(c), unit(m), unit(y), unit(k))
}

const gammaEncode = (value: number): number => {
  const v = unit(value)
  return 255 * (v <= 0.0031308 ? 12.92 * v : 1.055 * v ** (1 / 2.4) - 0.055)
}

/** CIE XYZ, relative to `white`, as sRGB. */
const xyzToRgb = (x: number, y: number, z: number, white: ReadonlyArray<number>): Rgb => {
  // Scale to the D65 white of sRGB
  const X = x / (white[0] || 1) * 0.95047
  const Y = y / (white[1] || 1)
  const Z = z / (white[2] || 1) * 1.08883
  return [
    gammaEncode(3.2404542 * X - 1.5371385 * Y - 0.4985314 * Z),
    gammaEncode(-0.969266 * X + 1.8760108 * Y + 0.041556 * Z),
    gammaEncode(0.0556434 * X - 0.2040259 * Y + 1.0572252 * Z)
  ]
}

const labSpace = (white: ReadonlyArray<number>, limits: ReadonlyArray<number>): ColorSpace => {
  const [aMin = -100, aMax = 100, bMin = -100, bMax = 100] = limits
  const inverse = (t: number): number => t >= 6 / 29 ? t * t * t : (108 / 841) * (t - 4 / 29)
  return {
    name: "Lab",
    components: 3,
    initial: [0, Math.max(0, aMin), Math.max(0, bMin)],
    range: () => [0, 100, aMin, aMax, bMin, bMax],
    toRgb: ([l = 0, a = 0, b = 0]) => {
      const m = (clamp(l, 0, 100) + 16) / 116
      return xyzToRgb(
        (white[0] ?? 1) * inverse(m + clamp(a, aMin, aMax) / 500),
        (white[1] ?? 1) * inverse(m),
        (white[2] ?? 1) * inverse(m - clamp(b, bMin, bMax) / 200),
        white
      )
    }
  }
}

/** The gamma of each component, and what each adds to X, Y and Z. */
const calibratedRgb = (
  white: ReadonlyArray<number>,
  gamma: ReadonlyArray<number>,
  matrix: ReadonlyArray<number>
): ColorSpace => {
  const [gr = 1, gg = 1, gb = 1] = gamma
  const [xa = 1, ya = 0, za = 0, xb = 0, yb = 1, zb = 0, xc = 0, yc = 0, zc = 1] = matrix
  return {
    name: "CalRGB",
    components: 3,
    initial: [0, 0, 0],
    range: unitRange(3),
    toRgb: ([r, g, b]) => {
      const a = unit(r) ** gr
      const c = unit(g) ** gg
      const d = unit(b) ** gb
      return xyzToRgb(xa * a + xb * c + xc * d, ya * a + yb * c + yc * d, za * a + zb * c + zc * d, white)
    }
  }
}

const calibratedGray = (gamma: number): ColorSpace => ({
  name: "CalGray",
  components: 1,
  initial: [0],
  range: unitRange(1),
  toRgb: ([gray]) => {
    const value = gammaEncode(unit(gray) ** gamma)
    return [value, value, value]
  }
})

const patternSpace = (under: ColorSpace | undefined): ColorSpace => ({
  name: "Pattern",
  components: under?.components ?? 0,
  initial: [],
  range: () => [],
  toRgb: () => [0, 0, 0],
  under
})

const deviceSpace = (name: string): ColorSpace | undefined => {
  switch (name) {
    case "DeviceGray":
    case "CalGray":
    case "G":
      return deviceGray
    case "DeviceRGB":
    case "CalRGB":
    case "RGB":
      return deviceRgb
    case "DeviceCMYK":
    case "CMYK":
      return deviceCmyk
    case "Pattern":
      return patternSpace(undefined)
    default:
      return undefined
  }
}

const byComponents = (components: number | undefined): ColorSpace | undefined =>
  components === 1 ? deviceGray : components === 3 ? deviceRgb : components === 4 ? deviceCmyk : undefined

/**
 * Reads a colour space. `named` holds the colour spaces of the page's resources. An ICC
 * profile is taken as the device space with as many components, as most profiles in PDF
 * files are sRGB or stand for a press.
 */
export const readColorSpace = (
  loader: Loader,
  value: PdfValue | undefined,
  named: PdfValue | undefined,
  depth = 0
): Effect.Effect<ColorSpace | undefined, OfficeError> =>
  Effect.gen(function*() {
    const space = loader.resolve(value)
    if (depth > 8) return undefined
    if (isName(space)) {
      const own = isDict(named) ? named.entries.get(space.value) : undefined
      const device = deviceSpace(space.value)
      if (device !== undefined || own === undefined) return device
      return yield* readColorSpace(loader, own, undefined, depth + 1)
    }
    if (!isArray(space)) return undefined
    const family = loader.resolve(space.items[0])
    if (!isName(family)) return undefined
    const item = (index: number) => loader.resolve(space.items[index])
    const nested = (index: number) => readColorSpace(loader, space.items[index], named, depth + 1)
    switch (family.value) {
      case "ICCBased": {
        const profile = item(1)
        if (!isStream(profile)) return undefined
        const n = loader.resolve(profile.dict.entries.get("N"))
        const device = byComponents(typeof n === "number" ? n : undefined)
        if (device !== undefined) return device
        return yield* readColorSpace(loader, profile.dict.entries.get("Alternate"), named, depth + 1)
      }
      case "Lab": {
        const dict = item(1)
        if (!isDict(dict)) return undefined
        const white = numbersIn(loader, dict.entries.get("WhitePoint"))
        return labSpace(white.length === 3 ? white : [0.9505, 1, 1.089], numbersIn(loader, dict.entries.get("Range")))
      }
      case "CalRGB": {
        const dict = item(1)
        if (!isDict(dict)) return deviceRgb
        const white = numbersIn(loader, dict.entries.get("WhitePoint"))
        return calibratedRgb(
          white.length === 3 ? white : [0.9505, 1, 1.089],
          numbersIn(loader, dict.entries.get("Gamma")),
          numbersIn(loader, dict.entries.get("Matrix"))
        )
      }
      case "CalGray": {
        const dict = item(1)
        const gamma = isDict(dict) ? loader.resolve(dict.entries.get("Gamma")) : undefined
        return calibratedGray(typeof gamma === "number" ? gamma : 1)
      }
      case "Pattern": {
        const under = space.items.length > 1 ? yield* nested(1) : undefined
        return patternSpace(under)
      }
      case "Indexed":
      case "I": {
        const base = yield* nested(1)
        const highest = item(2)
        const lookup = item(3)
        if (base === undefined || typeof highest !== "number") return undefined
        const bytes = isStream(lookup)
          ? yield* loader.decode(lookup)
          : isString(lookup)
          ? decodeStringBytes(lookup)
          : new Uint8Array()
        const range = base.range(8)
        const colors: Array<Rgb> = []
        for (let i = 0; i <= clamp(highest, 0, 255); i++) {
          colors.push(base.toRgb(Arr.makeBy(base.components, (k) => {
            const low = range[k * 2]!
            return low + (bytes[i * base.components + k] ?? 0) / 255 * (range[k * 2 + 1]! - low)
          })))
        }
        return {
          name: "Indexed",
          components: 1,
          initial: [0],
          range: (bits) => [0, 2 ** bits - 1],
          toRgb: ([index = 0]) => colors[clamp(Math.round(index), 0, colors.length - 1)]!
        }
      }
      case "Separation":
      case "DeviceN": {
        const names = item(1)
        const components = isArray(names) ? names.items.length : 1
        const alternate = yield* nested(2)
        const tint = yield* readFunction(loader, space.items[3])
        if (alternate === undefined || components === 0) return undefined
        // The colorant None leaves no mark, but is drawn through its alternate here
        return {
          name: family.value,
          components,
          initial: Arr.makeBy(components, () => 1),
          range: unitRange(components),
          toRgb: (values) =>
            tint === undefined
              ? deviceGray.toRgb([1 - unit(values[0])])
              : alternate.toRgb(tint(values))
        }
      }
      default:
        return deviceSpace(family.value)
    }
  })
