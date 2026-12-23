/**
 * Writes baseline JPEG files, with the example tables of the standard (ITU-T T.81, annex K).
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import { clamp } from "./geometry.ts"
import { zigzag } from "./jpeg.ts"
import { surveyPixels } from "./png.ts"

/** How coarsely each frequency is kept at quality 50, along the zigzag. */
const lightSteps = [
  16,
  11,
  12,
  14,
  12,
  10,
  16,
  14,
  13,
  14,
  18,
  17,
  16,
  19,
  24,
  40,
  26,
  24,
  22,
  22,
  24,
  49,
  35,
  37,
  29,
  40,
  58,
  51,
  61,
  60,
  57,
  51,
  56,
  55,
  64,
  72,
  92,
  78,
  64,
  68,
  87,
  69,
  55,
  56,
  80,
  109,
  81,
  87,
  95,
  98,
  103,
  104,
  103,
  62,
  77,
  113,
  121,
  112,
  100,
  120,
  92,
  101,
  103,
  99
]
const colorSteps = [
  17,
  18,
  18,
  24,
  21,
  24,
  47,
  26,
  26,
  47,
  99,
  66,
  56,
  66,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99,
  99
]

/** A Huffman table: how many codes there are of each length, then what they stand for. */
interface CodeTable {
  readonly counts: ReadonlyArray<number>
  readonly values: ReadonlyArray<number>
}

const dcValues = Array.from({ length: 12 }, (_, i) => i)
const lightDc: CodeTable = { counts: [0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0], values: dcValues }
const colorDc: CodeTable = { counts: [0, 3, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0], values: dcValues }

const hexBytes = (hex: string): ReadonlyArray<number> =>
  Array.from({ length: hex.length / 2 }, (_, i) => Number.parseInt(Str.slice(i * 2, i * 2 + 2)(hex), 16))

const lightAc: CodeTable = {
  counts: [0, 2, 1, 3, 3, 2, 4, 3, 5, 5, 4, 4, 0, 0, 1, 0x7d],
  values: hexBytes(
    "01020300041105122131410613516107227114328191a1082342b1c11552d1f02433627282090a161718191a25262728292a3435363738393a" +
      "434445464748494a535455565758595a636465666768696a737475767778797a838485868788898a92939495969798999aa2a3a4a5a6a7a8a9" +
      "aab2b3b4b5b6b7b8b9bac2c3c4c5c6c7c8c9cad2d3d4d5d6d7d8d9dae1e2e3e4e5e6e7e8e9eaf1f2f3f4f5f6f7f8f9fa"
  )
}
const colorAc: CodeTable = {
  counts: [0, 2, 1, 2, 4, 4, 3, 4, 7, 5, 4, 4, 0, 1, 2, 0x77],
  values: hexBytes(
    "000102031104052131061241510761711322328108144291a1b1c109233352f0156272d10a162434e125f11718191a262728292a3536373839" +
      "3a434445464748494a535455565758595a636465666768696a737475767778797a82838485868788898a92939495969798999aa2a3a4a5a6a7" +
      "a8a9aab2b3b4b5b6b7b8b9bac2c3c4c5c6c7c8c9cad2d3d4d5d6d7d8d9dae2e3e4e5e6e7e8e9eaf2f3f4f5f6f7f8f9fa"
  )
}

/** The code and its length for each value. */
const codesOf = ({ counts, values }: CodeTable): readonly [codes: Uint16Array, lengths: Uint8Array] => {
  const codes = new Uint16Array(256)
  const lengths = new Uint8Array(256)
  let code = 0
  let k = 0
  for (const [i, count] of counts.entries()) {
    for (let n = 0; n < count; n++) {
      codes[values[k]!] = code++
      lengths[values[k++]!] = i + 1
    }
    code <<= 1
  }
  return [codes, lengths]
}

/** `cosines[u * 8 + x]`, scaled so that the transform keeps lengths. */
const cosines = Float64Array.from(
  { length: 64 },
  (_, i) => Math.cos(((2 * (i & 7) + 1) * (i >> 3) * Math.PI) / 16) * (i < 8 ? Math.SQRT1_2 : 1) / 2
)

const scaledSteps = (steps: ReadonlyArray<number>, quality: number): ReadonlyArray<number> => {
  const scale = quality < 50 ? 5000 / quality : 200 - 2 * quality
  return Arr.map(steps, (step) => clamp(Math.floor((step * scale + 50) / 100), 1, 255))
}

/**
 * Writes RGBA pixels as a JPEG over a background, as the format has no transparency.
 * Colours are kept at half the detail below a quality of 90.
 */
export const writeJpeg = (
  width: number,
  height: number,
  data: ArrayLike<number>,
  quality: number,
  background: readonly [number, number, number]
): Uint8Array => {
  let out = new Uint8Array(Math.max(4096, (width * height) >> 2))
  let length = 0
  const push = (byte: number) => {
    if (length === out.length) {
      const larger = new Uint8Array(out.length * 2)
      larger.set(out)
      out = larger
    }
    out[length++] = byte
  }
  const segment = (marker: number, body: ReadonlyArray<number>) => {
    push(0xff)
    push(marker)
    push((body.length + 2) >> 8)
    push((body.length + 2) & 255)
    for (const byte of body) push(byte)
  }

  const { gray, opaque } = surveyPixels(data)
  const plain = gray && (opaque || (background[0] === background[1] && background[0] === background[2]))
  const halved = !plain && quality < 90
  const lightQ = scaledSteps(lightSteps, quality)
  const colorQ = scaledSteps(colorSteps, quality)

  push(0xff)
  push(0xd8)
  segment(0xe0, [0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0])
  segment(0xdb, [0, ...lightQ])
  if (!plain) segment(0xdb, [1, ...colorQ])
  segment(0xc0, [
    8,
    height >> 8,
    height & 255,
    width >> 8,
    width & 255,
    ...(plain ? [1, 1, 0x11, 0] : [3, 1, halved ? 0x22 : 0x11, 0, 2, 0x11, 1, 3, 0x11, 1])
  ])
  const table = (id: number, { counts, values }: CodeTable) => segment(0xc4, [id, ...counts, ...values])
  table(0x00, lightDc)
  table(0x10, lightAc)
  if (!plain) {
    table(0x01, colorDc)
    table(0x11, colorAc)
  }
  segment(0xda, plain ? [1, 1, 0, 0, 63, 0] : [3, 1, 0, 2, 0x11, 3, 0x11, 0, 63, 0])

  let bits = 0
  let bitCount = 0
  const write = (value: number, size: number) => {
    bits = (bits << size) | value
    bitCount += size
    while (bitCount >= 8) {
      const byte = (bits >> (bitCount - 8)) & 255
      push(byte)
      // A byte of ones would read as the start of a marker
      if (byte === 255) push(0)
      bitCount -= 8
    }
    bits &= (1 << bitCount) - 1
  }

  const half = new Float64Array(64)
  const quantized = new Int32Array(64)
  const writeBlock = (
    block: Float64Array,
    steps: ReadonlyArray<number>,
    [dcCodes, dcLengths]: ReturnType<typeof codesOf>,
    [acCodes, acLengths]: ReturnType<typeof codesOf>,
    previous: number
  ): number => {
    for (let y = 0; y < 8; y++) {
      for (let u = 0; u < 8; u++) {
        let sum = 0
        for (let x = 0; x < 8; x++) sum += block[y * 8 + x]! * cosines[u * 8 + x]!
        half[y * 8 + u] = sum
      }
    }
    for (let u = 0; u < 8; u++) {
      for (let v = 0; v < 8; v++) {
        let sum = 0
        for (let y = 0; y < 8; y++) sum += half[y * 8 + u]! * cosines[v * 8 + y]!
        block[v * 8 + u] = sum
      }
    }
    let last = 0
    for (let k = 0; k < 64; k++) {
      const value = clamp(Math.round(block[zigzag[k]!]! / steps[k]!), -1023, 1023)
      quantized[k] = value
      if (value !== 0) last = k
    }
    const writeValue = (value: number, size: number) => write(value < 0 ? value + (1 << size) - 1 : value, size)
    const dc = quantized[0]!
    const step = dc - previous
    const dcSize = 32 - Math.clz32(Math.abs(step))
    write(dcCodes[dcSize]!, dcLengths[dcSize]!)
    if (dcSize > 0) writeValue(step, dcSize)
    let zeros = 0
    for (let k = 1; k <= last; k++) {
      const value = quantized[k]!
      if (value === 0) {
        zeros++
        continue
      }
      for (; zeros > 15; zeros -= 16) write(acCodes[0xf0]!, acLengths[0xf0]!)
      const size = 32 - Math.clz32(Math.abs(value))
      const symbol = (zeros << 4) | size
      write(acCodes[symbol]!, acLengths[symbol]!)
      writeValue(value, size)
      zeros = 0
    }
    if (last < 63) write(acCodes[0]!, acLengths[0]!)
    return dc
  }

  const lightCodes = [codesOf(lightDc), codesOf(lightAc)] as const
  const colorCodes = [codesOf(colorDc), codesOf(colorAc)] as const
  const unit = halved ? 16 : 8
  // The brightness and two colours of the pixels of one unit
  const planes = [new Float64Array(unit * unit), new Float64Array(unit * unit), new Float64Array(unit * unit)] as const
  const block = new Float64Array(64)
  let [dcY, dcB, dcR] = [0, 0, 0]
  for (let top = 0; top < height; top += unit) {
    for (let left = 0; left < width; left += unit) {
      for (let y = 0; y < unit; y++) {
        const row = Math.min(height - 1, top + y) * width
        for (let x = 0; x < unit; x++) {
          // Past the edge the last pixels repeat
          const from = (row + Math.min(width - 1, left + x)) * 4
          const alpha = data[from + 3]! / 255
          const r = data[from]! * alpha + background[0] * (1 - alpha)
          const g = data[from + 1]! * alpha + background[1] * (1 - alpha)
          const b = data[from + 2]! * alpha + background[2] * (1 - alpha)
          const at = y * unit + x
          planes[0][at] = 0.299 * r + 0.587 * g + 0.114 * b - 128
          planes[1][at] = -0.168736 * r - 0.331264 * g + 0.5 * b
          planes[2][at] = 0.5 * r - 0.418688 * g - 0.081312 * b
        }
      }
      for (let by = 0; by < unit; by += 8) {
        for (let bx = 0; bx < unit; bx += 8) {
          for (let i = 0; i < 64; i++) block[i] = planes[0][(by + (i >> 3)) * unit + bx + (i & 7)]!
          dcY = writeBlock(block, lightQ, lightCodes[0], lightCodes[1], dcY)
        }
      }
      if (plain) continue
      const shrink = (plane: Float64Array) => {
        if (!halved) {
          block.set(plane)
          return
        }
        for (let i = 0; i < 64; i++) {
          const at = (i >> 3) * 2 * unit + (i & 7) * 2
          block[i] = (plane[at]! + plane[at + 1]! + plane[at + unit]! + plane[at + unit + 1]!) / 4
        }
      }
      shrink(planes[1])
      dcB = writeBlock(block, colorQ, colorCodes[0], colorCodes[1], dcB)
      shrink(planes[2])
      dcR = writeBlock(block, colorQ, colorCodes[0], colorCodes[1], dcR)
    }
  }
  // Ones fill the last byte
  if (bitCount > 0) write((1 << (8 - bitCount)) - 1, 8 - bitCount)
  push(0xff)
  push(0xd9)
  return out.slice(0, length)
}
