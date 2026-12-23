/**
 * Decodes JPEG images: baseline, extended and progressive, with any sampling.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"

export interface DecodedJpeg {
  readonly width: number
  readonly height: number
  readonly components: number
  /** Eight-bit samples, interleaved: grey, RGB or CMYK. */
  readonly data: Uint8Array
}

export const zigzag = new Uint8Array([
  0,
  1,
  8,
  16,
  9,
  2,
  3,
  10,
  17,
  24,
  32,
  25,
  18,
  11,
  4,
  5,
  12,
  19,
  26,
  33,
  40,
  48,
  41,
  34,
  27,
  20,
  13,
  6,
  7,
  14,
  21,
  28,
  35,
  42,
  49,
  56,
  57,
  50,
  43,
  36,
  29,
  22,
  15,
  23,
  30,
  37,
  44,
  51,
  58,
  59,
  52,
  45,
  38,
  31,
  39,
  46,
  53,
  60,
  61,
  54,
  47,
  55,
  62,
  63
])

/** For each 16-bit lookahead of up to 8 bits a direct answer, and the canonical limits for the rest. */
interface Huffman {
  readonly fast: Uint16Array
  readonly maxCode: Int32Array
  readonly offset: Int32Array
  readonly values: Uint8Array
}

const makeHuffman = (counts: Uint8Array, values: Uint8Array): Huffman => {
  const fast = new Uint16Array(256)
  const maxCode = new Int32Array(18).fill(-1)
  const offset = new Int32Array(17)
  let code = 0
  let k = 0
  for (let length = 1; length <= 16; length++) {
    offset[length] = k - code
    for (let i = 0; i < counts[length - 1]!; i++, k++, code++) {
      if (length <= 8) {
        const from = code << (8 - length)
        for (let j = 0; j < 1 << (8 - length); j++) fast[from + j] = (length << 8) | values[k]!
      }
    }
    maxCode[length] = counts[length - 1]! > 0 ? code - 1 : -1
    code <<= 1
  }
  return { fast, maxCode, offset, values }
}

interface Component {
  readonly id: number
  readonly h: number
  readonly v: number
  readonly table: number
  /** Blocks across and down, as stored (whole MCUs) and as needed. */
  readonly stride: number
  readonly rows: number
  readonly blocksAcross: number
  readonly blocksDown: number
  readonly coefficients: Int16Array
  dc: number
  dcTable: number
  acTable: number
}

const c1 = Math.cos(Math.PI / 16)
const c2 = Math.cos(2 * Math.PI / 16)
const c3 = Math.cos(3 * Math.PI / 16)
const c4 = Math.cos(4 * Math.PI / 16)
const c5 = Math.cos(5 * Math.PI / 16)
const c6 = Math.cos(6 * Math.PI / 16)
const c7 = Math.cos(7 * Math.PI / 16)

/** One dimension of the inverse transform, in place, over 8 values `step` apart. */
const inverse8 = (b: Float32Array, at: number, step: number): void => {
  const s0 = b[at]! * c4
  const s1 = b[at + step]!
  const s2 = b[at + 2 * step]!
  const s3 = b[at + 3 * step]!
  const s4 = b[at + 4 * step]! * c4
  const s5 = b[at + 5 * step]!
  const s6 = b[at + 6 * step]!
  const s7 = b[at + 7 * step]!
  const e0 = s0 + s4
  const e1 = s0 - s4
  const e2 = s2 * c2 + s6 * c6
  const e3 = s2 * c6 - s6 * c2
  const a0 = e0 + e2
  const a3 = e0 - e2
  const a1 = e1 + e3
  const a2 = e1 - e3
  const o0 = s1 * c1 + s3 * c3 + s5 * c5 + s7 * c7
  const o1 = s1 * c3 - s3 * c7 - s5 * c1 - s7 * c5
  const o2 = s1 * c5 - s3 * c1 + s5 * c7 + s7 * c3
  const o3 = s1 * c7 - s3 * c5 + s5 * c3 - s7 * c1
  b[at] = (a0 + o0) / 2
  b[at + 7 * step] = (a0 - o0) / 2
  b[at + step] = (a1 + o1) / 2
  b[at + 6 * step] = (a1 - o1) / 2
  b[at + 2 * step] = (a2 + o2) / 2
  b[at + 5 * step] = (a2 - o2) / 2
  b[at + 3 * step] = (a3 + o3) / 2
  b[at + 4 * step] = (a3 - o3) / 2
}

/** The samples of a component, a plane of whole blocks. */
const transformBlocks = (component: Component, quant: Uint16Array): Uint8ClampedArray => {
  const width = component.stride * 8
  const plane = new Uint8ClampedArray(width * component.rows * 8)
  const work = new Float32Array(64)
  for (let row = 0; row < component.blocksDown; row++) {
    for (let column = 0; column < component.blocksAcross; column++) {
      const from = (row * component.stride + column) * 64
      let flat = true
      for (let i = 0; i < 64; i++) {
        const value = component.coefficients[from + i]!
        if (i > 0 && value !== 0) flat = false
        work[i] = value * quant[i]!
      }
      const to = row * 8 * width + column * 8
      if (flat) {
        const value = work[0]! / 8 + 128
        for (let y = 0; y < 8; y++) plane.fill(value, to + y * width, to + y * width + 8)
        continue
      }
      for (let i = 0; i < 8; i++) inverse8(work, i, 8)
      for (let i = 0; i < 64; i += 8) inverse8(work, i, 1)
      for (let y = 0; y < 8; y++) {
        for (let x = 0; x < 8; x++) plane[to + y * width + x] = work[y * 8 + x]! + 128
      }
    }
  }
  return plane
}

/**
 * Decodes a JPEG. `transform` says whether the colours are stored as brightness and hue,
 * for files that do not say so themselves. A file cut short keeps what came before.
 */
export const decodeJpeg = (
  bytes: Uint8Array,
  maxPixels: number,
  transform?: boolean
): DecodedJpeg | undefined => {
  let at = 0
  while (at + 1 < bytes.length && !(bytes[at] === 0xff && bytes[at + 1] === 0xd8)) at++
  at += 2
  const u16 = (offset: number): number => (bytes[offset]! << 8) | bytes[offset + 1]!
  const quantTables: Array<Uint16Array> = []
  const dcTables: Array<Huffman> = []
  const acTables: Array<Huffman> = []
  let components: Array<Component> = []
  let width = 0
  let height = 0
  let progressive = false
  let restartInterval = 0
  let mcusAcross = 0
  let mcusDown = 0
  let maxH = 1
  let maxV = 1
  let adobe: number | undefined
  let jfif = false
  let scanned = false

  const decodeScan = (from: number, scan: ReadonlyArray<Component>, params: ReadonlyArray<number>): number => {
    const [start = 0, end = 63, high = 0, low = 0] = params
    let position = from
    let bits = 0
    let bitCount = 0
    let ended = false
    const fill = (count: number) => {
      while (bitCount < count) {
        let byte = 0
        if (!ended) {
          byte = bytes[position] ?? -1
          if (byte === -1) {
            ended = true
            byte = 0
          } else if (byte === 0xff) {
            const next = bytes[position + 1]
            if (next === 0) position += 2
            else {
              // A marker: the data ends here, and zeros follow
              ended = true
              byte = 0
            }
          } else position++
        }
        bits = ((bits << 8) | byte) & 0xffffff
        bitCount += 8
      }
    }
    const readBits = (count: number): number => {
      if (count === 0) return 0
      fill(count)
      bitCount -= count
      return (bits >> bitCount) & ((1 << count) - 1)
    }
    const signed = (count: number): number => {
      const value = readBits(count)
      return count > 0 && value < 1 << (count - 1) ? value - (1 << count) + 1 : value
    }
    const symbol = (table: Huffman | undefined): number => {
      if (table === undefined) return 0
      fill(8)
      const quick = table.fast[(bits >> (bitCount - 8)) & 0xff]!
      if (quick !== 0) {
        bitCount -= quick >> 8
        return quick & 0xff
      }
      let code = readBits(8)
      for (let length = 9; length <= 16; length++) {
        code = (code << 1) | readBits(1)
        if (table.maxCode[length]! >= code && code + table.offset[length]! >= 0) {
          return table.values[code + table.offset[length]!] ?? 0
        }
      }
      return 0
    }

    let run = 0
    const block = (component: Component, index: number) => {
      const data = component.coefficients
      const base = index * 64
      const ac = acTables[component.acTable]
      if (!progressive) {
        const size = symbol(dcTables[component.dcTable])
        component.dc += signed(size & 15)
        data[base] = component.dc
        for (let k = 1; k < 64;) {
          const code = symbol(ac)
          const length = code & 15
          const zeros = code >> 4
          if (length === 0) {
            if (zeros !== 15) break
            k += 16
            continue
          }
          k += zeros
          if (k > 63) break
          data[base + zigzag[k]!] = signed(length)
          k++
        }
        return
      }
      if (start === 0) {
        if (high === 0) {
          const size = symbol(dcTables[component.dcTable])
          component.dc += signed(size & 15)
          data[base] = component.dc << low
        } else if (readBits(1) === 1) data[base] = data[base]! | (1 << low)
        return
      }
      if (high === 0) {
        if (run > 0) {
          run--
          return
        }
        for (let k = start; k <= end;) {
          const code = symbol(ac)
          const length = code & 15
          const zeros = code >> 4
          if (length === 0) {
            if (zeros < 15) {
              run = (1 << zeros) - 1 + readBits(zeros)
              break
            }
            k += 16
            continue
          }
          k += zeros
          if (k > 63) break
          data[base + zigzag[k]!] = signed(length) * (1 << low)
          k++
        }
        return
      }
      // Refinement: one more bit for what is there already, and new values of one bit
      const bit = 1 << low
      const refine = (i: number) => {
        const value = data[i]!
        if (readBits(1) === 1 && (Math.abs(value) & bit) === 0) data[i] = value > 0 ? value + bit : value - bit
      }
      let k = start
      if (run === 0) {
        while (k <= end) {
          const code = symbol(ac)
          let zeros = code >> 4
          let value = 0
          if ((code & 15) === 0) {
            if (zeros < 15) {
              run = (1 << zeros) + readBits(zeros)
              break
            }
          } else value = readBits(1) === 1 ? bit : -bit
          while (k <= end) {
            const i = base + zigzag[k]!
            if (data[i] !== 0) refine(i)
            else if (zeros === 0) {
              if (value !== 0) data[i] = value
              k++
              break
            } else zeros--
            k++
          }
          if (ended && bitCount === 0) break
        }
      }
      if (run > 0) {
        for (; k <= end; k++) {
          const i = base + zigzag[k]!
          if (data[i] !== 0) refine(i)
        }
        run--
      }
    }

    const single = scan.length === 1 ? scan[0]! : undefined
    const total = single === undefined ? mcusAcross * mcusDown : single.blocksAcross * single.blocksDown
    for (const component of scan) component.dc = 0
    for (let mcu = 0; mcu < total; mcu++) {
      if (restartInterval > 0 && mcu > 0 && mcu % restartInterval === 0) {
        bitCount = 0
        bits = 0
        ended = false
        run = 0
        for (const component of scan) component.dc = 0
        // Find the restart marker, wherever damaged data left off
        while (position + 1 < bytes.length && !(bytes[position] === 0xff && bytes[position + 1]! >= 0xc0)) position++
        if (bytes[position + 1]! >= 0xd0 && bytes[position + 1]! <= 0xd7) position += 2
        else break
      }
      if (single !== undefined) {
        const row = Math.floor(mcu / single.blocksAcross)
        block(single, row * single.stride + mcu % single.blocksAcross)
      } else {
        const row = Math.floor(mcu / mcusAcross)
        const column = mcu % mcusAcross
        for (const component of scan) {
          for (let v = 0; v < component.v; v++) {
            for (let h = 0; h < component.h; h++) {
              block(component, (row * component.v + v) * component.stride + column * component.h + h)
            }
          }
        }
      }
      if (ended && restartInterval === 0 && bitCount <= 0 && position >= bytes.length) break
    }
    return position
  }

  while (at + 3 < bytes.length) {
    if (bytes[at] !== 0xff) {
      at++
      continue
    }
    const marker = bytes[at + 1]!
    if (marker === 0xff) {
      at++
      continue
    }
    at += 2
    if (marker === 0xd9) break
    if (marker === 0 || marker === 1 || Num.between(marker, { minimum: 0xd0, maximum: 0xd8 })) continue
    const size = u16(at)
    const end = at + size
    if (size < 2) break
    if (marker === 0xdb) {
      for (let p = at + 2; p < end;) {
        const info = bytes[p++]!
        const table = new Uint16Array(64)
        for (let i = 0; i < 64; i++) {
          if (info >> 4 === 0) table[zigzag[i]!] = bytes[p++]!
          else {
            table[zigzag[i]!] = u16(p)
            p += 2
          }
        }
        quantTables[info & 15] = table
      }
    } else if (marker === 0xc4) {
      for (let p = at + 2; p + 17 <= end;) {
        const info = bytes[p++]!
        const counts = bytes.subarray(p, p + 16)
        p += 16
        let count = 0
        for (const n of counts) count += n
        const table = makeHuffman(counts, bytes.slice(p, p + count))
        p += count
        if (info >> 4 === 0) dcTables[info & 15] = table
        else acTables[info & 15] = table
      }
    } else if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
      progressive = marker === 0xc2
      if (bytes[at + 2] !== 8) return undefined
      height = u16(at + 3)
      width = u16(at + 5)
      const count = bytes[at + 7]!
      if (width === 0 || height === 0 || width * height > maxPixels || count === 0 || count > 4) return undefined
      const specs: Array<readonly [id: number, h: number, v: number, table: number]> = []
      for (let i = 0; i < count; i++) {
        const p = at + 8 + i * 3
        specs.push([bytes[p]!, Math.max(1, bytes[p + 1]! >> 4), Math.max(1, bytes[p + 1]! & 15), bytes[p + 2]!])
      }
      maxH = Arr.reduce(specs, 1, (most, spec) => Math.max(most, spec[1]))
      maxV = Arr.reduce(specs, 1, (most, spec) => Math.max(most, spec[2]))
      mcusAcross = Math.ceil(width / (8 * maxH))
      mcusDown = Math.ceil(height / (8 * maxV))
      components = Arr.map(specs, ([id, h, v, table]) => ({
        id,
        h,
        v,
        table,
        stride: mcusAcross * h,
        rows: mcusDown * v,
        blocksAcross: Math.ceil(Math.ceil(width * h / maxH) / 8),
        blocksDown: Math.ceil(Math.ceil(height * v / maxV) / 8),
        coefficients: new Int16Array(mcusAcross * h * mcusDown * v * 64),
        dc: 0,
        dcTable: 0,
        acTable: 0
      }))
    } else if (marker === 0xda) {
      const count = bytes[at + 2]!
      const scan: Array<Component> = []
      for (let i = 0; i < count; i++) {
        const id = bytes[at + 3 + i * 2]!
        const tables = bytes[at + 4 + i * 2]!
        const component = Option.getOrUndefined(Arr.findFirst(components, (c) => c.id === id))
        if (component === undefined) continue
        component.dcTable = tables >> 4
        component.acTable = tables & 15
        scan.push(component)
      }
      const p = at + 3 + count * 2
      if (scan.length === 0) return undefined
      const last = Math.min(63, bytes[p + 1]!)
      at = decodeScan(end, scan, [bytes[p]!, last, bytes[p + 2]! >> 4, bytes[p + 2]! & 15])
      scanned = true
      continue
    } else if (marker === 0xdd) restartInterval = u16(at + 2)
    else if (marker === 0xe0) jfif = bytes[at + 2] === 0x4a && bytes[at + 3] === 0x46
    else if (marker === 0xee && size >= 14 && bytes[at + 2] === 0x41 && bytes[at + 3] === 0x64) adobe = bytes[at + 13]!
    // Arithmetic coding, lossless and hierarchical JPEG are not used in PDF files
    else if (Num.between(marker, { minimum: 0xc3, maximum: 0xcf }) && marker !== 0xc8 && marker !== 0xcc) {
      return undefined
    }
    at = end
  }
  if (!scanned || components.length === 0) return undefined

  const count = components.length
  const data = new Uint8Array(width * height * count)
  for (const [index, component] of components.entries()) {
    const plane = transformBlocks(component, quantTables[component.table] ?? new Uint16Array(64).fill(1))
    const stride = component.stride * 8
    if (component.h === maxH && component.v === maxV) {
      for (let y = 0; y < height; y++) {
        for (let x = 0, to = y * width * count + index, from = y * stride; x < width; x++, to += count) {
          data[to] = plane[from + x]!
        }
      }
      continue
    }
    // Smaller planes are spread over the image, blending between their samples
    const scaleX = component.h / maxH
    const scaleY = component.v / maxV
    const planeWidth = Math.ceil(width * scaleX)
    const planeHeight = Math.ceil(height * scaleY)
    for (let y = 0; y < height; y++) {
      const sy = Math.max(0, (y + 0.5) * scaleY - 0.5)
      const y0 = Math.min(planeHeight - 1, Math.floor(sy))
      const y1 = Math.min(planeHeight - 1, y0 + 1)
      const fy = sy - y0
      for (let x = 0, to = y * width * count + index; x < width; x++, to += count) {
        const sx = Math.max(0, (x + 0.5) * scaleX - 0.5)
        const x0 = Math.min(planeWidth - 1, Math.floor(sx))
        const x1 = Math.min(planeWidth - 1, x0 + 1)
        const fx = sx - x0
        const top = plane[y0 * stride + x0]! * (1 - fx) + plane[y0 * stride + x1]! * fx
        const bottom = plane[y1 * stride + x0]! * (1 - fx) + plane[y1 * stride + x1]! * fx
        data[to] = top * (1 - fy) + bottom * fy + 0.5
      }
    }
  }

  const ids = Arr.map(components, (component) => component.id)
  const namedRgb = ids[0] === 0x52 && ids[1] === 0x47 && ids[2] === 0x42
  const asHue = count === 3
    ? adobe !== undefined ? adobe !== 0 : jfif ? true : transform ?? !namedRgb
    : count === 4 && (adobe !== undefined ? adobe === 2 : transform === true)
  if (asHue) {
    const out = new Uint8ClampedArray(data.buffer)
    for (let i = 0; i < data.length; i += count) {
      const y = data[i]!
      const cb = data[i + 1]! - 128
      const cr = data[i + 2]! - 128
      const r = y + 1.402 * cr
      const g = y - 0.344136 * cb - 0.714136 * cr
      const b = y + 1.772 * cb
      out[i] = count === 4 ? 255 - r : r
      out[i + 1] = count === 4 ? 255 - g : g
      out[i + 2] = count === 4 ? 255 - b : b
    }
  }
  return { width, height, components: count, data }
}
