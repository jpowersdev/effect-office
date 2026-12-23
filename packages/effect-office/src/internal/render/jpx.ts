/**
 * Decodes JPEG 2000 images: ITU-T T.800, both the file format and bare codestreams.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import { ArithmeticDecoder } from "./arithmetic.ts"
import { damaged, isDamaged } from "./damaged.ts"
import { clamp } from "./geometry.ts"

const ceilDiv = (value: number, by: number): number => Math.ceil(value / by)

// -- The parameters of a codestream ---------------------------------------------------

interface ComponentSize {
  readonly bits: number
  readonly signed: boolean
  /** The pixels between two samples. */
  readonly stepX: number
  readonly stepY: number
}

interface ImageSize {
  readonly x0: number
  readonly y0: number
  readonly x1: number
  readonly y1: number
  readonly tileWidth: number
  readonly tileHeight: number
  readonly tileX: number
  readonly tileY: number
  readonly tilesAcross: number
  readonly tilesDown: number
  readonly components: ReadonlyArray<ComponentSize>
}

/** How the blocks of a component are coded. */
interface Coding {
  readonly levels: number
  /** The sizes of code blocks, as powers of two. */
  readonly blockWidth: number
  readonly blockHeight: number
  readonly style: number
  readonly reversible: boolean
  /** The sizes of precincts by resolution, as powers of two. */
  readonly precincts: ReadonlyArray<readonly [width: number, height: number]>
}

/** What holds for all components of a tile. */
interface Order {
  readonly progression: number
  readonly layers: number
  readonly mixed: boolean
}

interface Quantization {
  readonly style: number
  readonly guard: number
  readonly steps: ReadonlyArray<readonly [exponent: number, mantissa: number]>
}

/** A part of the packets and the order they come in. */
interface Progression {
  readonly fromResolution: number
  readonly toResolution: number
  readonly fromComponent: number
  readonly toComponent: number
  readonly toLayer: number
  readonly order: number
}

/** The parameters of a tile, or those that all tiles start from. */
interface Parameters {
  order: Order | undefined
  coding: Coding | undefined
  quantization: Quantization | undefined
  readonly codings: Map<number, Coding>
  readonly quantizations: Map<number, Quantization>
  readonly shifts: Map<number, number>
  progressions: Array<Progression>
}

const newParameters = (): Parameters => ({
  order: undefined,
  coding: undefined,
  quantization: undefined,
  codings: new Map(),
  quantizations: new Map(),
  shifts: new Map(),
  progressions: []
})

interface TileData {
  readonly parameters: Parameters
  readonly body: Array<Uint8Array>
  /** Packet headers that are stored apart from the packets. */
  readonly headers: Array<Uint8Array>
  readonly ownHeaders: Array<readonly [index: number, data: Uint8Array]>
}

interface Codestream {
  readonly size: ImageSize
  readonly parameters: Parameters
  readonly tiles: ReadonlyMap<number, TileData>
}

const u16 = (data: Uint8Array, at: number): number => ((data[at] ?? 0) << 8) | (data[at + 1] ?? 0)
const u32 = (data: Uint8Array, at: number): number => u16(data, at) * 65536 + u16(data, at + 2)

const readSize = (data: Uint8Array, at: number): ImageSize => {
  const count = u16(data, at + 34)
  const components: Array<ComponentSize> = []
  for (let i = 0; i < count; i++) {
    const depth = data[at + 36 + i * 3] ?? 0
    components.push({
      bits: (depth & 0x7f) + 1,
      signed: (depth & 0x80) !== 0,
      stepX: data[at + 37 + i * 3] ?? 0,
      stepY: data[at + 38 + i * 3] ?? 0
    })
  }
  const [x1, y1, x0, y0, tileWidth, tileHeight, tileX, tileY] = Arr.map(
    [2, 6, 10, 14, 18, 22, 26, 30],
    (offset) => u32(data, at + offset)
  ) as [number, number, number, number, number, number, number, number]
  if (
    count === 0 || count > 16384 || x1 <= x0 || y1 <= y0 || tileWidth === 0 || tileHeight === 0 || tileX > x0 ||
    tileY > y0 || Arr.some(components, (component) => component.stepX === 0 || component.stepY === 0)
  ) damaged("a wrong size")
  const tilesAcross = ceilDiv(x1 - tileX, tileWidth)
  const tilesDown = ceilDiv(y1 - tileY, tileHeight)
  return { x0, y0, x1, y1, tileWidth, tileHeight, tileX, tileY, tilesAcross, tilesDown, components }
}

const readCoding = (data: Uint8Array, at: number, ownPrecincts: boolean): Coding => {
  const levels = data[at] ?? 0
  const blockWidth = ((data[at + 1] ?? 0) & 15) + 2
  const blockHeight = ((data[at + 2] ?? 0) & 15) + 2
  if (levels > 32 || blockWidth > 10 || blockHeight > 10 || blockWidth + blockHeight > 12) damaged("a wrong block size")
  const precincts: Array<readonly [number, number]> = []
  for (let i = 0; i <= levels; i++) {
    const size = ownPrecincts ? data[at + 5 + i] ?? 0xff : 0xff
    precincts.push([size & 15, size >> 4])
  }
  return {
    levels,
    blockWidth,
    blockHeight,
    style: data[at + 3] ?? 0,
    reversible: data[at + 4] === 1,
    precincts
  }
}

const readQuantization = (data: Uint8Array, at: number, end: number): Quantization => {
  const flags = data[at] ?? 0
  const style = flags & 31
  const steps: Array<readonly [number, number]> = []
  if (style === 0) { for (let i = at + 1; i < end; i++) steps.push([data[i]! >> 3, 0]) }
  else {
    for (let i = at + 1; i + 1 < end; i += 2) {
      const value = u16(data, i)
      steps.push([value >> 11, value & 0x7ff])
    }
  }
  return { style, guard: flags >> 5, steps }
}

/** Reads the segments of a codestream, and sorts what follows them by tile. */
const readCodestream = (data: Uint8Array, start: number): Codestream | undefined => {
  let at = start + 2
  let size: ImageSize | undefined
  const main = newParameters()
  const tiles = new Map<number, TileData>()
  const packed: Array<readonly [index: number, data: Uint8Array]> = []
  let tile: TileData | undefined
  let tileEnd = data.length
  const parts: Array<TileData> = []

  while (at + 1 < data.length) {
    const marker = u16(data, at)
    if (marker === 0xffd9) break
    if (marker === 0xff93) {
      // The packets of a part of a tile
      if (tile === undefined) break
      const end = clamp(tileEnd, at + 2, data.length)
      tile.body.push(data.subarray(at + 2, end))
      at = end
      tile = undefined
      continue
    }
    if (marker < 0xff00) break
    const from = at + 4
    const end = Math.min(data.length, at + 2 + Math.max(2, u16(data, at + 2)))
    const parameters = tile === undefined ? main : tile.parameters
    const wide = size !== undefined && size.components.length > 256
    const componentAt = (offset: number): number => wide ? u16(data, offset) : data[offset] ?? 0
    const after = from + (wide ? 2 : 1)
    switch (marker) {
      case 0xff51:
        size = readSize(data, from)
        break
      case 0xff52:
        parameters.order = {
          progression: data[from + 1] ?? 0,
          layers: u16(data, from + 2),
          mixed: data[from + 4] === 1
        }
        parameters.coding = readCoding(data, from + 5, ((data[from] ?? 0) & 1) === 1)
        break
      case 0xff53:
        parameters.codings.set(componentAt(from), readCoding(data, after + 1, ((data[after] ?? 0) & 1) === 1))
        break
      case 0xff5c:
        parameters.quantization = readQuantization(data, from, end)
        break
      case 0xff5d:
        parameters.quantizations.set(componentAt(from), readQuantization(data, after, end))
        break
      case 0xff5e:
        parameters.shifts.set(componentAt(from), data[after + 1] ?? 0)
        break
      case 0xff5f: {
        const step = wide ? 9 : 7
        for (let i = from; i + step <= end; i += step) {
          const next = i + (wide ? 3 : 2)
          const last = componentAt(next + 3)
          parameters.progressions.push({
            fromResolution: data[i]!,
            fromComponent: componentAt(i + 1),
            toLayer: u16(data, next),
            toResolution: data[next + 2]!,
            toComponent: last === 0 ? 256 : last,
            order: data[next + (wide ? 5 : 4)]!
          })
        }
        break
      }
      case 0xff60:
        packed.push([data[from] ?? 0, data.subarray(from + 1, end)])
        break
      case 0xff61:
        tile?.ownHeaders.push([data[from] ?? 0, data.subarray(from + 1, end)])
        break
      case 0xff90: {
        const index = u16(data, from)
        const length = u32(data, from + 2)
        tileEnd = length === 0 ? data.length : at + length
        tile = tiles.get(index)
        if (tile === undefined) {
          tile = { parameters: newParameters(), body: [], headers: [], ownHeaders: [] }
          tiles.set(index, tile)
        }
        parts.push(tile)
        break
      }
    }
    at = end
  }
  if (size === undefined) return undefined

  // Headers for the whole file come in one piece for each part of a tile
  const all = joined(Arr.map(packed.sort(([a], [b]) => a - b), ([, piece]) => piece))
  let position = 0
  for (const part of parts) {
    if (position + 4 > all.length) break
    const length = u32(all, position)
    part.headers.push(all.subarray(position + 4, position + 4 + length))
    position += 4 + length
  }
  for (const { headers, ownHeaders } of tiles.values()) {
    for (const [, piece] of ownHeaders.sort(([a], [b]) => a - b)) headers.push(piece)
  }
  return { size, parameters: main, tiles }
}

const joined = (pieces: ReadonlyArray<Uint8Array>): Uint8Array => {
  if (pieces.length === 1) return pieces[0]!
  let length = 0
  for (const piece of pieces) length += piece.length
  const out = new Uint8Array(length)
  let at = 0
  for (const piece of pieces) {
    out.set(piece, at)
    at += piece.length
  }
  return out
}

// -- The parts of a tile --------------------------------------------------------------

/** Some bytes of a block: whole passes, that share one run of the decoder. */
interface Run {
  passes: number
  readonly most: number
  readonly pieces: Array<Uint8Array>
}

interface Block {
  /** Where the block is in its band, from the band's first sample. */
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  included: boolean
  /** The highest bits that are all zero, and so not stored. */
  empty: number
  lengthBits: number
  readonly runs: Array<Run>
}

/** The blocks that a precinct has in one band. */
interface PrecinctBand {
  readonly across: number
  readonly blocks: Array<Block>
  readonly inclusion: TagTree
  readonly zeros: TagTree
}

interface Band {
  /** 0 LL, 1 HL, 2 LH, 3 HH. */
  readonly kind: number
  readonly x0: number
  readonly y0: number
  readonly x1: number
  readonly y1: number
  /** Where the band goes among the samples of the component. */
  readonly left: number
  readonly top: number
  readonly planes: number
  readonly step: number
  readonly blocks: Array<Block>
}

interface Resolution {
  readonly width: number
  readonly height: number
  readonly x0: number
  readonly y0: number
  readonly bands: ReadonlyArray<Band>
  readonly blockWidth: number
  readonly blockHeight: number
  /** The size of a precinct in its bands, as powers of two. */
  readonly precinctWidth: number
  readonly precinctHeight: number
}

interface Precinct {
  readonly resolution: Resolution
  readonly level: number
  readonly component: number
  /** Which precinct of the resolution it is. */
  readonly column: number
  readonly row: number
  readonly index: number
  /** Where it starts in the image, which some orders go by. */
  readonly x: number
  readonly y: number
  nextLayer: number
  bands: ReadonlyArray<PrecinctBand> | undefined
}

/** Tells the least of many numbers without storing each: annex B.10.2. */
class TagTree {
  private readonly widths: Array<number> = []
  private readonly starts: Array<number> = []
  private readonly values: Uint8Array
  private readonly lows: Uint16Array

  constructor(width: number, height: number) {
    let nodes = 0
    let w = width
    let h = height
    while (true) {
      this.widths.push(w)
      this.starts.push(nodes)
      nodes += w * h
      if (w * h <= 1) break
      w = (w + 1) >> 1
      h = (h + 1) >> 1
    }
    // Whether a node's value is known
    this.values = new Uint8Array(nodes)
    this.lows = new Uint16Array(nodes)
  }

  /** Reads until it is known whether the value of a leaf is below `limit`. */
  isBelow(x: number, y: number, limit: number, bits: PacketBits): boolean {
    let low = 0
    let known = false
    for (let level = this.widths.length - 1; level >= 0; level--) {
      const node = this.starts[level]! + (y >> level) * this.widths[level]! + (x >> level)
      low = Math.max(low, this.lows[node]!)
      known = this.values[node] === 1
      while (low < limit && !known) {
        if (bits.bit() === 1) known = true
        else low++
      }
      this.values[node] = known ? 1 : 0
      this.lows[node] = low
    }
    return known && low < limit
  }
}

/** The bits of a packet's header. */
class PacketBits {
  private readonly data: Uint8Array
  at: number
  private byte = 0
  private left = 0

  constructor(data: Uint8Array, at: number) {
    this.data = data
    this.at = at
  }

  bit(): number {
    if (this.left === 0) {
      // After a byte of ones comes a bit that is not part of the data
      this.left = this.byte === 0xff ? 7 : 8
      if (this.at >= this.data.length) damaged("a packet that ends early")
      this.byte = this.data[this.at++]!
    }
    this.left--
    return (this.byte >> this.left) & 1
  }
  bits(count: number): number {
    let value = 0
    for (let i = 0; i < count; i++) value = value * 2 + this.bit()
    return value
  }
  align(): void {
    if (this.byte === 0xff) this.at++
    this.byte = 0
    this.left = 0
  }
}

/** What each resolution of a component of a tile looks like. */
const layOut = (
  size: ComponentSize,
  coding: Coding,
  quantization: Quantization,
  shift: number,
  tile: { readonly x0: number; readonly y0: number; readonly x1: number; readonly y1: number }
) => {
  const { levels } = coding
  const x0 = ceilDiv(tile.x0, size.stepX)
  const y0 = ceilDiv(tile.y0, size.stepY)
  const x1 = ceilDiv(tile.x1, size.stepX)
  const y1 = ceilDiv(tile.y1, size.stepY)
  const resolutions: Array<Resolution> = []
  let lowWidth = 0
  let lowHeight = 0
  for (let r = 0; r <= levels; r++) {
    const scale = 2 ** (levels - r)
    const rx0 = ceilDiv(x0, scale)
    const ry0 = ceilDiv(y0, scale)
    const width = ceilDiv(x1, scale) - rx0
    const height = ceilDiv(y1, scale) - ry0
    const [precinctWidth, precinctHeight] = coding.precincts[r]!
    const half = r === 0 ? 0 : 1
    if (precinctWidth < half || precinctHeight < half) damaged("a wrong precinct size")
    const bands = Arr.map(r === 0 ? [0] : [1, 2, 3], (kind): Band => {
      const depth = r === 0 ? levels : levels - r + 1
      const right = kind & 1
      const below = kind >> 1
      const at = (value: number, isHigh: number) => ceilDiv(value - 2 ** (depth - 1) * isHigh, 2 ** depth)
      const index = r === 0 ? 0 : (r - 1) * 3 + kind
      const derived = quantization.style === 1
      const [exponent, mantissa] = quantization.steps[derived ? 0 : index] ?? [0, 0]
      const own = derived ? exponent - (r === 0 ? 0 : r - 1) : exponent
      const gain = kind === 0 ? 0 : kind === 3 ? 2 : 1
      return {
        kind,
        x0: at(x0, right),
        y0: at(y0, below),
        x1: at(x1, right),
        y1: at(y1, below),
        left: right === 1 ? lowWidth : 0,
        top: below === 1 ? lowHeight : 0,
        planes: quantization.guard + own - 1 + shift,
        step: coding.reversible ? 1 : 2 ** (size.bits + gain - own) * (1 + mantissa / 2048),
        blocks: []
      }
    })
    resolutions.push({
      width,
      height,
      x0: rx0,
      y0: ry0,
      bands,
      blockWidth: Math.min(coding.blockWidth, precinctWidth - half),
      blockHeight: Math.min(coding.blockHeight, precinctHeight - half),
      precinctWidth: precinctWidth - half,
      precinctHeight: precinctHeight - half
    })
    lowWidth = width
    lowHeight = height
  }
  return { x0, y0, width: x1 - x0, height: y1 - y0, resolutions }
}

type TileComponent = ReturnType<typeof layOut>

const maxPrecincts = 2_000_000
const maxBlocks = 4_000_000

/** The precincts of a tile's component. */
const precinctsOf = (
  component: TileComponent,
  index: number,
  size: ComponentSize,
  tile: { readonly x0: number; readonly y0: number },
  into: Array<Precinct>
) => {
  const { resolutions } = component
  for (const [level, resolution] of resolutions.entries()) {
    const half = level === 0 ? 0 : 1
    if (resolution.width <= 0 || resolution.height <= 0) continue
    const width = 2 ** (resolution.precinctWidth + half)
    const height = 2 ** (resolution.precinctHeight + half)
    const firstColumn = Math.floor(resolution.x0 / width)
    const firstRow = Math.floor(resolution.y0 / height)
    const columns = ceilDiv(resolution.x0 + resolution.width, width) - firstColumn
    const rows = ceilDiv(resolution.y0 + resolution.height, height) - firstRow
    if (into.length + columns * rows > maxPrecincts) damaged("too many precincts")
    const scale = 2 ** (resolutions.length - 1 - level)
    for (let row = 0; row < rows; row++) {
      for (let column = 0; column < columns; column++) {
        into.push({
          resolution,
          level,
          component: index,
          column: firstColumn + column,
          row: firstRow + row,
          index: row * columns + column,
          x: column === 0 && resolution.x0 % width !== 0
            ? tile.x0
            : (firstColumn + column) * width * scale * size.stepX,
          y: row === 0 && resolution.y0 % height !== 0 ? tile.y0 : (firstRow + row) * height * scale * size.stepY,
          nextLayer: 0,
          bands: undefined
        })
      }
    }
  }
}

/** The blocks of a precinct, which are only made once a packet has some of them. */
const blocksOf = (precinct: Precinct, count: { blocks: number }): ReadonlyArray<PrecinctBand> => {
  const { column, resolution, row } = precinct
  const width = 2 ** resolution.precinctWidth
  const height = 2 ** resolution.precinctHeight
  const blockWidth = 2 ** resolution.blockWidth
  const blockHeight = 2 ** resolution.blockHeight
  return Arr.map(resolution.bands, (band) => {
    const x0 = Math.max(band.x0, column * width)
    const y0 = Math.max(band.y0, row * height)
    const x1 = Math.min(band.x1, (column + 1) * width)
    const y1 = Math.min(band.y1, (row + 1) * height)
    const blocks: Array<Block> = []
    if (x1 <= x0 || y1 <= y0) {
      return { across: 0, blocks, inclusion: new TagTree(0, 0), zeros: new TagTree(0, 0) }
    }
    const left = Math.floor(x0 / blockWidth)
    const top = Math.floor(y0 / blockHeight)
    const across = ceilDiv(x1, blockWidth) - left
    const down = ceilDiv(y1, blockHeight) - top
    count.blocks += across * down
    if (count.blocks > maxBlocks) damaged("too many blocks")
    for (let j = 0; j < down; j++) {
      for (let i = 0; i < across; i++) {
        const bx0 = Math.max(x0, (left + i) * blockWidth)
        const by0 = Math.max(y0, (top + j) * blockHeight)
        const block: Block = {
          x: bx0 - band.x0,
          y: by0 - band.y0,
          width: Math.min(x1, (left + i + 1) * blockWidth) - bx0,
          height: Math.min(y1, (top + j + 1) * blockHeight) - by0,
          included: false,
          empty: 0,
          lengthBits: 3,
          runs: []
        }
        blocks.push(block)
        band.blocks.push(block)
      }
    }
    return { across, blocks, inclusion: new TagTree(across, down), zeros: new TagTree(across, down) }
  })
}

const passCount = (bits: PacketBits): number => {
  if (bits.bit() === 0) return 1
  if (bits.bit() === 0) return 2
  const few = bits.bits(2)
  if (few < 3) return 3 + few
  const more = bits.bits(5)
  return more < 31 ? 6 + more : 37 + bits.bits(7)
}

const styles = { bypass: 1, reset: 2, terminate: 4, causal: 8, marks: 32, highThroughput: 64 } as const

/** The passes that the next run of a block can have. */
const mostPasses = (style: number, last: Run | undefined): number => {
  if ((style & styles.terminate) !== 0) return 1
  if ((style & styles.bypass) === 0) return 1000
  if (last === undefined) return 10
  return last.most === 1 || last.most === 10 ? 2 : 1
}

/** Reads the packets of a tile in their order. What a damaged file lacks stays empty. */
const readPackets = (
  data: TileData,
  order: Order,
  progressions: ReadonlyArray<Progression>,
  precincts: ReadonlyArray<Precinct>,
  codings: ReadonlyArray<Coding>
) => {
  const body = joined(data.body)
  const apart = data.headers.length > 0 ? joined(data.headers) : undefined
  let at = 0
  let headerAt = 0
  let steps = 0
  const count = { blocks: 0 }

  const readPacket = (precinct: Precinct, layer: number) => {
    if (++steps > 100_000_000) damaged("too many packets")
    if (precinct.nextLayer !== layer) return
    if (at >= body.length && (apart === undefined || headerAt >= apart.length)) damaged("a tile that ends early")
    precinct.nextLayer++
    // A mark can come before each packet
    if (body[at] === 0xff && body[at + 1] === 0x91) at += 6
    const bits = new PacketBits(apart ?? body, apart === undefined ? at : headerAt)
    const { style } = codings[precinct.component]!
    const found: Array<readonly [run: Run, passes: number, length: number]> = []
    if (bits.bit() === 1) {
      precinct.bands ??= blocksOf(precinct, count)
      for (const { across, blocks, inclusion, zeros } of precinct.bands) {
        for (const [i, block] of blocks.entries()) {
          const x = i % across
          const y = Math.floor(i / across)
          if (block.included) {
            if (bits.bit() === 0) continue
          } else {
            if (!inclusion.isBelow(x, y, layer + 1, bits)) continue
            block.included = true
            while (!zeros.isBelow(x, y, block.empty + 1, bits)) {
              if (++block.empty > 80) damaged("too many empty bits")
            }
          }
          let passes = passCount(bits)
          while (bits.bit() === 1) block.lengthBits++
          if (block.lengthBits > 32) damaged("a block that is too long")
          while (passes > 0) {
            let run = block.runs[block.runs.length - 1]
            if (run === undefined || run.passes >= run.most) {
              run = { passes: 0, most: mostPasses(style, run), pieces: [] }
              block.runs.push(run)
            }
            const taken = Math.min(passes, run.most - run.passes)
            run.passes += taken
            passes -= taken
            found.push([run, taken, bits.bits(block.lengthBits + 31 - Math.clz32(taken))])
          }
        }
      }
    }
    bits.align()
    const source = apart ?? body
    if (source[bits.at] === 0xff && source[bits.at + 1] === 0x92) bits.at += 2
    if (apart === undefined) at = bits.at
    else headerAt = bits.at
    for (const [run, passes, length] of found) {
      // Passes that are cut short would show as noise
      if (at + length > body.length) run.passes -= passes
      else if (length > 0) run.pieces.push(body.subarray(at, at + length))
      at += length
    }
  }

  const by = (...keys: ReadonlyArray<(precinct: Precinct) => number>) => (a: Precinct, b: Precinct): number => {
    for (const key of keys) {
      const difference = key(a) - key(b)
      if (difference !== 0) return difference
    }
    return 0
  }
  const level = (precinct: Precinct) => precinct.level
  const component = (precinct: Precinct) => precinct.component
  const index = (precinct: Precinct) => precinct.index
  const x = (precinct: Precinct) => precinct.x
  const y = (precinct: Precinct) => precinct.y
  const sorts = [
    by(level, component, index),
    by(level, component, index),
    by(level, y, x, component, index),
    by(y, x, component, level, index),
    by(component, y, x, level, index)
  ]

  for (const progression of progressions) {
    const chosen = Arr.filter(
      precincts,
      (precinct) =>
        precinct.level >= progression.fromResolution && precinct.level < progression.toResolution &&
        precinct.component >= progression.fromComponent && precinct.component < progression.toComponent
    ).sort(sorts[progression.order] ?? damaged("an unknown order"))
    const layers = Math.min(progression.toLayer, order.layers)
    if (progression.order === 0) {
      for (let layer = 0; layer < layers; layer++) for (const precinct of chosen) readPacket(precinct, layer)
    } else if (progression.order === 1) {
      for (let from = 0; from < chosen.length;) {
        let to = from
        while (to < chosen.length && chosen[to]!.level === chosen[from]!.level) to++
        for (let layer = 0; layer < layers; layer++) {
          for (let i = from; i < to; i++) readPacket(chosen[i]!, layer)
        }
        from = to
      }
    } else {
      for (const precinct of chosen) {
        for (let layer = 0; layer < layers; layer++) readPacket(precinct, layer)
      }
    }
  }
}

// -- Blocks ---------------------------------------------------------------------------

/** Bits that are stored as they are, except for one after each byte of ones. */
class RawBits {
  private readonly data: Uint8Array
  private at = 0
  private byte = 0
  private left = 0

  constructor(data: Uint8Array) {
    this.data = data
  }

  bit(): number {
    if (this.left === 0) {
      this.left = this.byte === 0xff ? 7 : 8
      this.byte = this.data[this.at++] ?? 0xff
    }
    this.left--
    return (this.byte >> this.left) & 1
  }
}

// How many neighbours have a value: diagonally times 16, to the sides times 4, and above
// and below. By that, the context to read whether a sample has one too.
const [acrossContexts, downContexts, diagonalContexts] = Arr.map(
  [0, 1, 2],
  (kind) =>
    Uint8Array.from({ length: 128 }, (_, counts) => {
      const diagonal = counts >> 4
      const sides = (counts >> 2) & 3
      const vertical = counts & 3
      if (kind === 2) {
        const straight = sides + vertical
        if (diagonal >= 3) return 8
        if (diagonal === 2) return straight >= 1 ? 7 : 6
        return Math.min(2, straight) + (diagonal === 1 ? 3 : 0)
      }
      const main = kind === 0 ? sides : vertical
      const other = kind === 0 ? vertical : sides
      if (main === 2) return 8
      if (main === 1) return other >= 1 ? 7 : diagonal >= 1 ? 6 : 5
      return other > 0 ? 2 + other : Math.min(2, diagonal)
    })
) as [Uint8Array, Uint8Array, Uint8Array]

const significant = 1
const negative = 2
const refined = 4
const visited = 8

const runContext = 17
const evenContext = 18

/** Decodes blocks: annex D. The arrays are kept from one block to the next. */
class BlockDecoder {
  private stride = 0
  private flags = new Uint8Array(0)
  private counts = new Uint8Array(0)
  /** Twice each value, so that a half can be told. */
  readonly values = new Int32Array(4096)
  private readonly contexts = new Uint8Array(19)
  private width = 0
  private height = 0
  private causal = false
  private zeroContexts = acrossContexts
  private decoder = new ArithmeticDecoder(new Uint8Array(0))
  private raw: RawBits | undefined

  private reset(): void {
    this.contexts.fill(0)
    this.contexts[0] = 4 * 2
    this.contexts[runContext] = 3 * 2
    this.contexts[evenContext] = 46 * 2
  }

  /** Decodes a block into `values`. */
  decode(block: Block, kind: number, planes: number, style: number): void {
    const { height, width } = block
    this.width = width
    this.height = height
    this.stride = width + 2
    this.causal = (style & styles.causal) !== 0
    this.zeroContexts = kind === 1 ? downContexts : kind === 3 ? diagonalContexts : acrossContexts
    const cells = this.stride * (height + 2)
    if (this.flags.length < cells) {
      this.flags = new Uint8Array(cells)
      this.counts = new Uint8Array(cells)
    } else {
      this.flags.fill(0, 0, cells)
      this.counts.fill(0, 0, cells)
    }
    this.values.fill(0, 0, width * height)
    this.reset()
    let plane = planes - 1
    let pass = 2
    let done = 0
    for (const run of block.runs) {
      const data = joined(run.pieces)
      const isRaw = (style & styles.bypass) !== 0 && done >= 10 && pass !== 2
      if (isRaw) this.raw = new RawBits(data)
      else {
        this.raw = undefined
        this.decoder = new ArithmeticDecoder(data)
      }
      for (let i = 0; i < run.passes; i++) {
        if (plane < 0) return
        if (pass === 0) this.spread(plane)
        else if (pass === 1) this.refine(plane)
        else {
          this.cleanUp(plane)
          if ((style & styles.marks) !== 0) { for (let k = 0; k < 4; k++) this.decoder.bit(this.contexts, evenContext) }
          plane--
        }
        if ((style & styles.reset) !== 0) this.reset()
        pass = (pass + 1) % 3
        done++
      }
    }
  }

  /** Reads the sign of a sample that has just got a value, and tells its neighbours. */
  private begin(cell: number, at: number, y: number, plane: number): void {
    const { counts, flags, raw, stride } = this
    let sign: number
    if (raw !== undefined) sign = raw.bit()
    else {
      const signOf = (flag: number): number => (flag & significant) === 0 ? 0 : (flag & negative) === 0 ? 1 : -1
      const sides = clamp(signOf(flags[cell - 1]!) + signOf(flags[cell + 1]!), -1, 1)
      const below = this.causal && (y & 3) === 3 ? 0 : signOf(flags[cell + stride]!)
      const vertical = clamp(signOf(flags[cell - stride]!) + below, -1, 1)
      const sum = sides * 3 + vertical
      sign = this.decoder.bit(this.contexts, 9 + Math.abs(sum)) ^ (sum < 0 ? 1 : 0)
    }
    flags[cell] = flags[cell]! | significant | (sign === 1 ? negative : 0)
    this.values[at] = 3 * 2 ** plane
    counts[cell - 1] = counts[cell - 1]! + 4
    counts[cell + 1] = counts[cell + 1]! + 4
    const down = cell + stride
    counts[down] = counts[down]! + 1
    counts[down - 1] = counts[down - 1]! + 16
    counts[down + 1] = counts[down + 1]! + 16
    // The rows of a stripe can be kept from knowing the next stripe
    if (this.causal && (y & 3) === 0) return
    const up = cell - stride
    counts[up] = counts[up]! + 1
    counts[up - 1] = counts[up - 1]! + 16
    counts[up + 1] = counts[up + 1]! + 16
  }

  /** Reads the samples next to ones that have a value. */
  private spread(plane: number): void {
    const { contexts, counts, decoder, flags, height, raw, stride, width, zeroContexts } = this
    for (let top = 0; top < height; top += 4) {
      const bottom = Math.min(height, top + 4)
      for (let x = 0; x < width; x++) {
        let cell = (top + 1) * stride + x + 1
        for (let y = top; y < bottom; y++, cell += stride) {
          if (counts[cell] === 0 || (flags[cell]! & significant) !== 0) continue
          flags[cell] = flags[cell]! | visited
          const bit = raw === undefined ? decoder.bit(contexts, zeroContexts[counts[cell]!]!) : raw.bit()
          if (bit === 1) this.begin(cell, y * width + x, y, plane)
        }
      }
    }
  }

  /** Reads the next bit of the samples that already had a value. */
  private refine(plane: number): void {
    const { contexts, counts, decoder, flags, height, raw, stride, values, width } = this
    const half = 2 ** plane
    for (let top = 0; top < height; top += 4) {
      const bottom = Math.min(height, top + 4)
      for (let x = 0; x < width; x++) {
        let cell = (top + 1) * stride + x + 1
        for (let y = top; y < bottom; y++, cell += stride) {
          const flag = flags[cell]!
          if ((flag & (significant | visited)) !== significant) continue
          const bit = raw === undefined
            ? decoder.bit(contexts, (flag & refined) !== 0 ? 16 : counts[cell] === 0 ? 14 : 15)
            : raw.bit()
          flags[cell] = flag | refined
          const at = y * width + x
          values[at] = values[at]! + (bit === 1 ? half : -half)
        }
      }
    }
  }

  /** Reads the samples that are left, four at a time where all around is empty. */
  private cleanUp(plane: number): void {
    const { contexts, counts, decoder, flags, height, stride, width, zeroContexts } = this
    for (let top = 0; top < height; top += 4) {
      const bottom = Math.min(height, top + 4)
      for (let x = 0; x < width; x++) {
        const first = (top + 1) * stride + x + 1
        let y = top
        if (
          bottom - top === 4 &&
          (flags[first]! | flags[first + stride]! | flags[first + stride * 2]! | flags[first + stride * 3]!) === 0 &&
          (counts[first]! | counts[first + stride]! | counts[first + stride * 2]! | counts[first + stride * 3]!) === 0
        ) {
          if (decoder.bit(contexts, runContext) === 0) continue
          y += (decoder.bit(contexts, evenContext) << 1) | decoder.bit(contexts, evenContext)
          this.begin(first + (y - top) * stride, y * width + x, y, plane)
          y++
        }
        let cell = first + (y - top) * stride
        for (; y < bottom; y++, cell += stride) {
          const flag = flags[cell]!
          if ((flag & (significant | visited)) === 0) {
            if (decoder.bit(contexts, zeroContexts[counts[cell]!]!) === 1) this.begin(cell, y * width + x, y, plane)
          } else flags[cell] = flag & ~visited
        }
        for (let k = first; k < cell; k += stride) flags[k] = flags[k]! & ~visited
      }
    }
  }

  isNegative(x: number, y: number): boolean {
    return (this.flags[(y + 1) * this.stride + x + 1]! & negative) !== 0
  }
}

// -- Wavelets -------------------------------------------------------------------------

type Samples = Int32Array | Float32Array

/** The rows of a lifting step: each `size` samples apart, with `lanes` side by side. */
const lift = (
  line: Samples,
  count: number,
  lanes: number,
  from: number,
  change: (line: Samples, to: number, before: number, after: number, lanes: number) => void
) => {
  for (let i = from; i < count; i += 2) {
    const before = i > 0 ? i - 1 : i + 1
    const after = i + 1 < count ? i + 1 : i - 1
    change(line, i * lanes, before * lanes, after * lanes, lanes)
  }
}

const smoothWhole = (line: Samples, to: number, before: number, after: number, lanes: number) => {
  for (let k = 0; k < lanes; k++) line[to + k] = line[to + k]! - ((line[before + k]! + line[after + k]! + 2) >> 2)
}
const detailWhole = (line: Samples, to: number, before: number, after: number, lanes: number) => {
  for (let k = 0; k < lanes; k++) line[to + k] = line[to + k]! + ((line[before + k]! + line[after + k]!) >> 1)
}
const step = (factor: number) => (line: Samples, to: number, before: number, after: number, lanes: number) => {
  for (let k = 0; k < lanes; k++) line[to + k] = line[to + k]! - factor * (line[before + k]! + line[after + k]!)
}
const lossySteps = [
  step(0.443506852043971),
  step(0.882911075530934),
  step(-0.052980118572961),
  step(-1.586134342059924)
] as const
const lossyScale = 1.230174104914001

/**
 * Undoes one step of the wavelet transform on `count` samples, `lanes` side by side.
 * `odd` says whether the first belongs to the details.
 */
const combineBands = (line: Samples, count: number, lanes: number, odd: number, reversible: boolean) => {
  if (count === 1) {
    if (odd === 1) { for (let k = 0; k < lanes; k++) line[k] = reversible ? Math.trunc(line[k]! / 2) : line[k]! / 2 }
    return
  }
  if (reversible) {
    lift(line, count, lanes, odd, smoothWhole)
    lift(line, count, lanes, 1 - odd, detailWhole)
    return
  }
  for (let i = 0; i < count; i++) {
    const scale = (i & 1) === odd ? lossyScale : 1 / lossyScale
    for (let k = i * lanes; k < (i + 1) * lanes; k++) line[k] = line[k]! * scale
  }
  lift(line, count, lanes, odd, lossySteps[0])
  lift(line, count, lanes, 1 - odd, lossySteps[1])
  lift(line, count, lanes, odd, lossySteps[2])
  lift(line, count, lanes, 1 - odd, lossySteps[3])
}

const batch = 16

/** Turns the bands of a component into its samples, in place. */
const undoWavelets = (samples: Samples, component: TileComponent, reversible: boolean) => {
  const stride = component.width
  const longest = Math.max(component.width, component.height) * batch
  const line: Samples = reversible ? new Int32Array(longest) : new Float32Array(longest)
  const { resolutions } = component
  for (let r = 1; r < resolutions.length; r++) {
    const { height, width, x0, y0 } = resolutions[r]!
    const low = resolutions[r - 1]!
    if (width === 0 || height === 0) continue
    const oddX = x0 & 1
    // The rows, several at a time, so that both directions work on neighbouring samples
    for (let top = 0; top < height; top += batch) {
      const lanes = Math.min(batch, height - top)
      for (let lane = 0; lane < lanes; lane++) {
        const row = (top + lane) * stride
        for (let i = 0; i < low.width; i++) line[(i * 2 + oddX) * lanes + lane] = samples[row + i]!
        for (let i = low.width; i < width; i++) {
          line[((i - low.width) * 2 + 1 - oddX) * lanes + lane] = samples[row + i]!
        }
      }
      combineBands(line, width, lanes, oddX, reversible)
      for (let lane = 0; lane < lanes; lane++) {
        const row = (top + lane) * stride
        for (let i = 0; i < width; i++) samples[row + i] = line[i * lanes + lane]!
      }
    }
    const oddY = y0 & 1
    for (let left = 0; left < width; left += batch) {
      const lanes = Math.min(batch, width - left)
      for (let i = 0; i < height; i++) {
        const to = (i < low.height ? i * 2 + oddY : (i - low.height) * 2 + 1 - oddY) * lanes
        const row = i * stride + left
        for (let k = 0; k < lanes; k++) line[to + k] = samples[row + k]!
      }
      combineBands(line, height, lanes, oddY, reversible)
      for (let i = 0; i < height; i++) {
        const row = i * stride + left
        for (let k = 0; k < lanes; k++) samples[row + k] = line[i * lanes + k]!
      }
    }
  }
}

// -- Tiles ----------------------------------------------------------------------------

/** The samples of a component, from 0 to `max`. */
interface PlaneOfSamples {
  readonly width: number
  readonly height: number
  readonly x0: number
  readonly y0: number
  readonly max: number
  readonly data: Uint8Array | Uint16Array
}

const decodeTile = (
  index: number,
  data: TileData,
  codestream: Codestream,
  planes: ReadonlyArray<PlaneOfSamples>,
  blocks: BlockDecoder
) => {
  const { parameters: main, size } = codestream
  const own = data.parameters
  const column = index % size.tilesAcross
  const row = Math.floor(index / size.tilesAcross)
  const tile = {
    x0: Math.max(size.x0, size.tileX + column * size.tileWidth),
    y0: Math.max(size.y0, size.tileY + row * size.tileHeight),
    x1: Math.min(size.x1, size.tileX + (column + 1) * size.tileWidth),
    y1: Math.min(size.y1, size.tileY + (row + 1) * size.tileHeight)
  }
  const order = own.order ?? main.order ?? damaged("a tile without parameters")
  const codings: Array<Coding> = []
  const shifts: Array<number> = []
  const components: Array<TileComponent> = []
  const precincts: Array<Precinct> = []
  for (const [i, component] of size.components.entries()) {
    const coding = own.codings.get(i) ?? own.coding ?? main.codings.get(i) ?? main.coding ??
      damaged("a tile without parameters")
    if ((coding.style & styles.highThroughput) !== 0) damaged("high throughput blocks")
    const quantization = own.quantizations.get(i) ?? own.quantization ?? main.quantizations.get(i) ??
      main.quantization ?? damaged("a tile without parameters")
    const shift = own.shifts.get(i) ?? main.shifts.get(i) ?? 0
    const laidOut = layOut(component, coding, quantization, shift, tile)
    codings.push(coding)
    shifts.push(shift)
    components.push(laidOut)
    precinctsOf(laidOut, i, component, tile, precincts)
  }

  const changes = own.progressions.length > 0 ? own.progressions : main.progressions
  const everything: Progression = {
    fromResolution: 0,
    toResolution: 33,
    fromComponent: 0,
    toComponent: size.components.length,
    toLayer: order.layers,
    order: order.progression
  }
  try {
    readPackets(data, order, changes.length > 0 ? changes : [everything], precincts, codings)
  } catch (error) {
    // The packets that were read show a rougher picture
    if (!isDamaged(error)) throw error
  }

  const decoded = Arr.map(components, (component, i): Samples => {
    const coding = codings[i]!
    const shift = shifts[i]!
    const { reversible } = coding
    const pixels = Math.max(0, component.width) * Math.max(0, component.height)
    const samples: Samples = reversible ? new Int32Array(pixels) : new Float32Array(pixels)
    if (pixels === 0) return samples
    for (const { bands } of component.resolutions) {
      for (const band of bands) {
        for (const block of band.blocks) {
          const depth = band.planes - block.empty
          if (block.runs.length === 0 || depth < 1 || depth > 30) continue
          blocks.decode(block, band.kind, depth, coding.style)
          const { values } = blocks
          const factor = band.step / 2
          for (let y = 0; y < block.height; y++) {
            const to = (band.top + block.y + y) * component.width + band.left + block.x
            for (let x = 0; x < block.width; x++) {
              let value = values[y * block.width + x]!
              if (value === 0) continue
              // A part of the picture can be stored with its bits moved up
              if (shift > 0 && value >= 2 ** (shift + 1)) value = Math.floor(value / 2 ** shift)
              value = reversible ? value >> 1 : value * factor
              samples[to + x] = blocks.isNegative(x, y) ? -value : value
            }
          }
        }
      }
    }
    undoWavelets(samples, component, reversible)
    return samples
  })

  const [first, second, third] = decoded
  if (
    order.mixed && first !== undefined && second !== undefined && third !== undefined &&
    first.length === second.length && first.length === third.length
  ) {
    if (codings[0]!.reversible) {
      for (let i = 0; i < first.length; i++) {
        const green = first[i]! - ((second[i]! + third[i]!) >> 2)
        first[i] = third[i]! + green
        third[i] = second[i]! + green
        second[i] = green
      }
    } else {
      for (let i = 0; i < first.length; i++) {
        const [light, blue, red] = [first[i]!, second[i]!, third[i]!]
        first[i] = light + 1.402 * red
        second[i] = light - 0.344136 * blue - 0.714136 * red
        third[i] = light + 1.772 * blue
      }
    }
  }

  for (const [i, samples] of decoded.entries()) {
    const component = components[i]!
    const plane = planes[i]!
    const { bits } = size.components[i]!
    const middle = 2 ** (bits - 1)
    // Samples of more than 16 bits lose the lowest
    const scale = bits > 16 ? 2 ** (16 - bits) : 1
    for (let y = 0; y < component.height; y++) {
      const to = (component.y0 - plane.y0 + y) * plane.width + component.x0 - plane.x0
      const from = y * component.width
      for (let x = 0; x < component.width; x++) {
        plane.data[to + x] = clamp(Math.round((samples[from + x]! + middle) * scale), 0, plane.max)
      }
    }
  }
}

// -- Files ----------------------------------------------------------------------------

/** What the boxes around a codestream say about its colours. */
interface FileInfo {
  start: number
  /** A number for a known colour space, from annex I. */
  space: number | undefined
  palette:
    | { readonly columns: number; readonly max: ReadonlyArray<number>; readonly entries: ReadonlyArray<number> }
    | undefined
  mapping: Array<readonly [component: number, column: number | undefined]>
  channels: Map<number, { readonly type: number; readonly place: number }>
}

const readBoxes = (data: Uint8Array): FileInfo => {
  const info: FileInfo = { start: -1, space: undefined, palette: undefined, mapping: [], channels: new Map() }
  const read = (from: number, to: number, depth: number) => {
    let at = from
    while (at + 8 <= to && info.start < 0) {
      let length = u32(data, at)
      const type = u32(data, at + 4)
      let start = at + 8
      if (length === 1) {
        length = u32(data, at + 8) * 2 ** 32 + u32(data, at + 12)
        start = at + 16
      }
      const end = length === 0 ? to : Math.min(to, at + length)
      if (end < start) return
      if (type === 0x6a703263) info.start = start
      else if (type === 0x6a703268 && depth === 0) read(start, end, 1)
      else if (type === 0x636f6c72) {
        // Only the first description of the colours counts
        if (data[start] === 1) info.space ??= u32(data, start + 3)
      } else if (type === 0x70636c72) {
        const count = u16(data, start)
        const columns = data[start + 2] ?? 0
        const depths = Arr.map(Array.from(data.subarray(start + 3, start + 3 + columns)), (depth) => (depth & 0x7f) + 1)
        const entries: Array<number> = []
        let position = start + 3 + columns
        for (let i = 0; i < count; i++) {
          for (const depth of depths) {
            entries.push(depth > 8 ? u16(data, position) : data[position] ?? 0)
            position += depth > 8 ? 2 : 1
          }
        }
        if (columns > 0 && count > 0) {
          info.palette = { columns, max: Arr.map(depths, (depth) => 2 ** Math.min(16, depth) - 1), entries }
        }
      } else if (type === 0x636d6170) {
        for (let i = start; i + 4 <= end; i += 4) {
          info.mapping.push([u16(data, i), data[i + 2] === 1 ? data[i + 3]! : undefined])
        }
      } else if (type === 0x63646566) {
        const count = u16(data, start)
        for (let i = 0; i < count && start + 8 + i * 6 <= end; i++) {
          const entry = start + 2 + i * 6
          info.channels.set(u16(data, entry), { type: u16(data, entry + 2), place: u16(data, entry + 4) })
        }
      }
      at = end
    }
  }
  if (u16(data, 0) === 0xff4f) info.start = 0
  else read(0, data.length, 0)
  if (info.start < 0 || u16(data, info.start) !== 0xff4f) {
    // Boxes that are damaged can still have an image after them
    info.start = -1
    for (let i = 0; i + 3 < data.length; i++) {
      if (data[i] === 0xff && data[i + 1] === 0x4f && data[i + 2] === 0xff && data[i + 3] === 0x51) {
        info.start = i
        break
      }
    }
  }
  return info
}

export interface DecodedJpx {
  readonly width: number
  readonly height: number
  /** The colours to a pixel, without its opacity. */
  readonly components: number
  readonly data: Uint8Array
  readonly alpha: Uint8Array | undefined
}

/** One value for each pixel, from 0 to `max`. */
type Channel = { readonly max: number; readonly at: (x: number, y: number) => number }

/**
 * Decodes a JPEG 2000 image to 8 bits a sample. With `indexed`, the first component is
 * given as it is stored, for a colour space that looks its colours up. `wanted` is the
 * number of colours that the image should have, where that is known.
 */
export const decodeJpx = (
  data: Uint8Array,
  maxPixels: number,
  indexed: boolean,
  wanted?: number
): DecodedJpx | string => {
  try {
    const info = readBoxes(data)
    const codestream = info.start < 0 ? undefined : readCodestream(data, info.start)
    if (codestream === undefined) return "a JPEG 2000 image that cannot be decoded"
    const { size, tiles } = codestream
    if ((size.x1 - size.x0) * (size.y1 - size.y0) * Math.max(1, size.components.length / 4) > maxPixels) {
      return "an image larger than Pdf.ReadLimits allows"
    }
    const planes = Arr.map(size.components, ({ bits, stepX, stepY }): PlaneOfSamples => {
      const x0 = ceilDiv(size.x0, stepX)
      const y0 = ceilDiv(size.y0, stepY)
      const width = ceilDiv(size.x1, stepX) - x0
      const height = ceilDiv(size.y1, stepY) - y0
      const cells = width * height
      return {
        x0,
        y0,
        width,
        height,
        max: 2 ** Math.min(16, bits) - 1,
        data: bits > 8 ? new Uint16Array(cells) : new Uint8Array(cells)
      }
    })
    const blocks = new BlockDecoder()
    const tileCount = size.tilesAcross * size.tilesDown
    let read = 0
    let last: string | undefined
    for (const [index, tile] of tiles) {
      if (index >= tileCount) continue
      try {
        decodeTile(index, tile, codestream, planes, blocks)
        read++
      } catch (error) {
        if (!isDamaged(error)) throw error
        last = error.message
      }
    }
    if (read === 0) {
      return last === undefined
        ? "a JPEG 2000 image that cannot be decoded"
        : `a JPEG 2000 image that cannot be decoded (${last})`
    }
    return toPixels(size, planes, info, indexed, wanted)
  } catch (error) {
    if (!isDamaged(error)) throw error
    return `a JPEG 2000 image that cannot be decoded (${error.message})`
  }
}

/** Puts the components of an image side by side. */
const toPixels = (
  size: ImageSize,
  planes: ReadonlyArray<PlaneOfSamples>,
  info: FileInfo,
  indexed: boolean,
  wanted: number | undefined
): DecodedJpx => {
  // Where all components skip the same pixels, the image is as small as they are
  const steps = size.components[0]!
  const isEven = Arr.every(size.components, ({ stepX, stepY }) => stepX === steps.stepX && stepY === steps.stepY)
  const width = isEven ? planes[0]!.width : size.x1 - size.x0
  const height = isEven ? planes[0]!.height : size.y1 - size.y0
  const channelOf = (index: number): Channel => {
    const plane = planes[index] ?? damaged("a component that is not there")
    if (isEven) return { max: plane.max, at: (x, y) => plane.data[y * plane.width + x]! }
    const { stepX, stepY } = size.components[index]!
    return {
      max: plane.max,
      at: (x, y) => {
        const column = clamp(Math.floor((size.x0 + x) / stepX) - plane.x0, 0, plane.width - 1)
        const row = clamp(Math.floor((size.y0 + y) / stepY) - plane.y0, 0, plane.height - 1)
        return plane.data[row * plane.width + column]!
      }
    }
  }
  const { palette } = info
  const channels: Array<Channel> = []
  if (palette !== undefined && !indexed && info.mapping.length > 0) {
    const highest = palette.entries.length / palette.columns - 1
    for (const [component, column] of info.mapping) {
      const from = channelOf(component)
      if (column === undefined) channels.push(from)
      else {
        channels.push({
          max: palette.max[column] ?? 255,
          at: (x, y) => palette.entries[clamp(from.at(x, y), 0, highest) * palette.columns + column] ?? 0
        })
      }
    }
  } else for (let i = 0; i < planes.length; i++) channels.push(channelOf(i))

  // The file can say which channel is which
  let colors: Array<Channel> = []
  let alpha: Channel | undefined
  for (const [i, channel] of channels.entries()) {
    const definition = info.channels.get(i)
    if (definition === undefined) colors.push(channel)
    else if (definition.type === 0) {
      if (Num.between(definition.place, { minimum: 1, maximum: channels.length })) {
        colors[definition.place - 1] = channel
      } else colors.push(channel)
    } else if (definition.type === 1 || definition.type === 2) alpha ??= channel
  }
  // A colour space with more colours than that goes before what the file says
  if (wanted !== undefined && colors.length < wanted && channels.length >= wanted) colors = channels
  const shown = indexed ? channels.slice(0, 1) : Arr.filter(colors, (channel) => channel !== undefined)
  const components = shown.length
  const out = new Uint8Array(width * height * components)
  for (const [c, { at, max }] of shown.entries()) {
    const scale = indexed ? 1 : 255 / max
    let to = c
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++, to += components) out[to] = Math.min(255, Math.round(at(x, y) * scale))
    }
  }
  if (info.space === 18 && components === 3) {
    for (let i = 0; i < out.length; i += 3) {
      const [light, blue, red] = [out[i]!, out[i + 1]! - 128, out[i + 2]! - 128]
      out[i] = clamp(Math.round(light + 1.402 * red), 0, 255)
      out[i + 1] = clamp(Math.round(light - 0.344136 * blue - 0.714136 * red), 0, 255)
      out[i + 2] = clamp(Math.round(light + 1.772 * blue), 0, 255)
    }
  }
  let opacity: Uint8Array | undefined
  if (alpha !== undefined) {
    opacity = new Uint8Array(width * height)
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) opacity[y * width + x] = Math.round(alpha.at(x, y) * 255 / alpha.max)
    }
  }
  return { width, height, components, data: out, alpha: opacity }
}
