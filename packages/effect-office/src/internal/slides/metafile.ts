/**
 * Decodes Windows Enhanced Metafiles (EMF) and Windows Metafiles (WMF) into self-contained SVG
 * documents so slides with legacy vector clipart and OLE previews render without native tools.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Base64 from "effect/encoding/Base64"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { escaped, shown } from "./svgCanvas.ts"

export interface DecodedMetafile {
  readonly svg: string
  /** Natural width and height in points. */
  readonly width: number
  readonly height: number
}

interface Pen {
  readonly _tag: "Pen"
  readonly style: number
  readonly width: number
  readonly color: string
  readonly cosmetic?: boolean | undefined
  readonly dash?: ReadonlyArray<number> | undefined
}

interface Brush {
  readonly _tag: "Brush"
  readonly style: number
  readonly color: string
}

interface GdiFont {
  readonly _tag: "Font"
  readonly height: number
  readonly family: string
  readonly bold: boolean
  readonly italic: boolean
  readonly underline?: boolean | undefined
  readonly strikeout?: boolean | undefined
  readonly escapement: number
  readonly charSet?: number | undefined
}

type GdiObject = Pen | Brush | GdiFont | { readonly _tag: "Other" }

interface DcState {
  wx: number
  wy: number
  wex: number
  wey: number
  vx: number
  vy: number
  vex: number
  vey: number
  hasWindowExt: boolean
  hasViewportExt: boolean
  mapMode: number
  m11: number
  m12: number
  m21: number
  m22: number
  dx: number
  dy: number
  cx: number
  cy: number
  pen: Pen
  brush: Brush
  font: GdiFont
  textColor: string
  bkColor: string
  bkMode: number
  polyFillMode: number
  arcDirection: number
  miterLimit: number
  textAlign: number
  clipId: string | undefined
  maskId: string | undefined
  clipRect: readonly [number, number, number, number] | undefined
  clipOffX: number
  clipOffY: number
  maskMinX: number
  maskMinY: number
  maskMaxX: number
  maskMaxY: number
  metaClips: ReadonlyArray<{
    readonly clipId: string | undefined
    readonly maskId: string | undefined
    readonly clipRect: readonly [number, number, number, number] | undefined
    readonly offX: number
    readonly offY: number
  }>
}

const defaultPen: Pen = { _tag: "Pen", style: 0, width: 1, color: "#000000", cosmetic: true }
const nullPen: Pen = { _tag: "Pen", style: 5, width: 0, color: "none" }
const defaultBrush: Brush = { _tag: "Brush", style: 0, color: "#ffffff" }
const nullBrush: Brush = { _tag: "Brush", style: 1, color: "none" }
const defaultFont: GdiFont = {
  _tag: "Font",
  height: 12,
  family: "sans-serif",
  bold: false,
  italic: false,
  escapement: 0
}

const stockObjects: Readonly<Record<number, GdiObject>> = {
  0: { _tag: "Brush", style: 0, color: "#ffffff" }, // WHITE_BRUSH
  1: { _tag: "Brush", style: 0, color: "#c0c0c0" }, // LTGRAY_BRUSH
  2: { _tag: "Brush", style: 0, color: "#808080" }, // GRAY_BRUSH
  3: { _tag: "Brush", style: 0, color: "#404040" }, // DKGRAY_BRUSH
  4: { _tag: "Brush", style: 0, color: "#000000" }, // BLACK_BRUSH
  5: nullBrush, // NULL_BRUSH
  6: { _tag: "Pen", style: 0, width: 1, color: "#ffffff", cosmetic: true }, // WHITE_PEN
  7: defaultPen, // BLACK_PEN
  8: nullPen // NULL_PEN
}

const colorRef = (v: number): string => {
  const r = Str.padStart(2, "0")((v & 0xff).toString(16))
  const g = Str.padStart(2, "0")(((v >>> 8) & 0xff).toString(16))
  const b = Str.padStart(2, "0")(((v >>> 16) & 0xff).toString(16))
  return `#${r}${g}${b}`
}

const cloneState = (s: DcState): DcState => ({ ...s })

const makeState = (): DcState => ({
  wx: 0,
  wy: 0,
  wex: 1,
  wey: 1,
  vx: 0,
  vy: 0,
  vex: 1,
  vey: 1,
  hasWindowExt: false,
  hasViewportExt: false,
  mapMode: 1,
  m11: 1,
  m12: 0,
  m21: 0,
  m22: 1,
  dx: 0,
  dy: 0,
  cx: 0,
  cy: 0,
  pen: defaultPen,
  brush: defaultBrush,
  font: defaultFont,
  textColor: "#000000",
  bkColor: "#ffffff",
  bkMode: 2,
  polyFillMode: 1,
  arcDirection: 1,
  miterLimit: 10,
  textAlign: 0,
  clipId: undefined,
  maskId: undefined,
  clipRect: undefined,
  clipOffX: 0,
  clipOffY: 0,
  maskMinX: 0,
  maskMinY: 0,
  maskMaxX: 0,
  maskMaxY: 0,
  metaClips: []
})

const mapPt = (s: DcState, x: number, y: number): readonly [number, number] => {
  const tx = s.m11 * x + s.m21 * y + s.dx
  const ty = s.m12 * x + s.m22 * y + s.dy
  const sx = Option.getOrElse(Num.divide(s.vex, s.wex), () => 1)
  const sy = Option.getOrElse(Num.divide(s.vey, s.wey), () => 1)
  return [(tx - s.wx) * sx + s.vx, (ty - s.wy) * sy + s.vy]
}

const scaleLen = (s: DcState, len: number): number => {
  const sx = Math.abs(Option.getOrElse(Num.divide(s.vex, s.wex), () => 1))
  const sy = Math.abs(Option.getOrElse(Num.divide(s.vey, s.wey), () => 1))
  const world = Math.hypot(s.m11, s.m12) || 1
  return Math.abs(len) * world * (sx + sy) / 2
}

const penDash = (s: DcState, w: number): string => {
  const ps = s.pen.style & 0x0f
  if (ps === 7 && s.pen.dash !== undefined && s.pen.dash.length > 0) {
    const scaled = Arr.map(s.pen.dash, (d) => shown(s.pen.cosmetic === true ? d : scaleLen(s, d)))
    return ` stroke-dasharray="${Arr.join(scaled, " ")}"`
  }
  if (ps === 8) return ` stroke-dasharray="${shown(w)} ${shown(w)}"`
  if (ps === 1) return ` stroke-dasharray="${shown(w * 4)} ${shown(w * 2)}"`
  if (ps === 2) return ` stroke-dasharray="${shown(w)} ${shown(w * 2)}"`
  if (ps === 3) return ` stroke-dasharray="${shown(w * 4)} ${shown(w * 2)} ${shown(w)} ${shown(w * 2)}"`
  if (ps === 4) {
    return ` stroke-dasharray="${shown(w * 4)} ${shown(w * 2)} ${shown(w)} ${shown(w * 2)} ${shown(w)} ${shown(w * 2)}"`
  }
  return ""
}

const strokeWidthOf = (s: DcState, minWidth: number): number => {
  if ((s.pen.style & 0x0f) === 5 || s.pen.color === "none") return 0
  const scaled = scaleLen(s, s.pen.width)
  return s.pen.cosmetic === true || s.pen.width === 0
    ? s.pen.width > 0 ? s.pen.width : 1
    : scaled > 0
    ? scaled
    : minWidth
}

const strokeAttrs = (s: DcState, minWidth: number): string => {
  const w = strokeWidthOf(s, minWidth)
  if (w === 0) return ` stroke="none"`
  const capBits = s.pen.style & 0x00000f00
  const cap = capBits === 0x00000200 ? "butt" : capBits === 0x00000100 ? "square" : "round"
  const joinBits = s.pen.style & 0x0000f000
  const join = joinBits === 0x00002000 ? "miter" : joinBits === 0x00001000 ? "bevel" : "round"
  const miter = join === "miter" ? ` stroke-miterlimit="${shown(s.miterLimit)}"` : ""
  return ` stroke="${s.pen.color}" stroke-width="${
    shown(w)
  }" stroke-linecap="${cap}" stroke-linejoin="${join}"${miter}${penDash(s, w)}`
}

const fillAttrs = (s: DcState): string => {
  if (s.brush.style === 1 || s.brush.color === "none") return ` fill="none"`
  const rule = s.polyFillMode === 2 ? "nonzero" : "evenodd"
  return ` fill="${s.brush.color}" fill-rule="${rule}"`
}

const parseHexRgb = (hex: string): number | undefined => {
  if (hex.length !== 7 || hex[0] !== "#") return undefined
  const v = Number.parseInt(Str.slice(1)(hex), 16)
  return Number.isFinite(v) ? v & 0xffffff : undefined
}

const rgbToHex = (rgb: number): string => `#${Str.padStart(6, "0")((rgb & 0xffffff).toString(16))}`

type SolidRect = {
  readonly x1: number
  readonly y1: number
  readonly x2: number
  readonly y2: number
  readonly rgb?: number
}

type BackdropEntry =
  | {
    readonly _tag: "rect"
    readonly x1: number
    readonly y1: number
    readonly x2: number
    readonly y2: number
    readonly rgb: number
    readonly coordKey: string
    readonly clipKey: string
  }
  | {
    readonly _tag: "unknown"
    readonly x1?: number
    readonly y1?: number
    readonly x2?: number
    readonly y2?: number
    readonly coordKey?: string
    readonly clipKey?: string
  }

const rectBackdropEntries = (
  lx: number,
  ly: number,
  lw: number,
  lh: number,
  sw: number,
  state: DcState,
  coordKey: string,
  clipKey: string
): ReadonlyArray<BackdropEntry> => {
  const fillRgb = state.brush.style === 1 ? undefined : parseHexRgb(state.brush.color)
  if (sw <= 0) {
    return fillRgb !== undefined
      ? [{ _tag: "rect", x1: lx, y1: ly, x2: lx + lw, y2: ly + lh, rgb: fillRgb, coordKey, clipKey }]
      : []
  }
  const half = sw / 2
  const out: Array<BackdropEntry> = []
  if (fillRgb === undefined && lw > sw && lh > sw) {
    out.push(
      { _tag: "unknown", x1: lx - half, y1: ly - half, x2: lx + lw + half, y2: ly + half, coordKey, clipKey },
      { _tag: "unknown", x1: lx - half, y1: ly + lh - half, x2: lx + lw + half, y2: ly + lh + half, coordKey, clipKey },
      { _tag: "unknown", x1: lx - half, y1: ly + half, x2: lx + half, y2: ly + lh - half, coordKey, clipKey },
      { _tag: "unknown", x1: lx + lw - half, y1: ly + half, x2: lx + lw + half, y2: ly + lh - half, coordKey, clipKey }
    )
  } else {
    out.push({
      _tag: "unknown",
      x1: lx - half,
      y1: ly - half,
      x2: lx + lw + half,
      y2: ly + lh + half,
      coordKey,
      clipKey
    })
    if (fillRgb !== undefined && lw > sw && lh > sw) {
      out.push({
        _tag: "rect",
        x1: lx + half,
        y1: ly + half,
        x2: lx + lw - half,
        y2: ly + lh - half,
        rgb: fillRgb,
        coordKey,
        clipKey
      })
    }
  }
  if ((state.pen.style & 0x0f) === 0) {
    const penRgb = parseHexRgb(state.pen.color)
    if (penRgb !== undefined) {
      if (lh > sw) {
        out.push(
          {
            _tag: "rect",
            x1: lx - half,
            y1: ly + half,
            x2: lx + half,
            y2: ly + lh - half,
            rgb: penRgb,
            coordKey,
            clipKey
          },
          {
            _tag: "rect",
            x1: lx + lw - half,
            y1: ly + half,
            x2: lx + lw + half,
            y2: ly + lh - half,
            rgb: penRgb,
            coordKey,
            clipKey
          }
        )
      }
      if (lw > sw) {
        out.push(
          {
            _tag: "rect",
            x1: lx + half,
            y1: ly - half,
            x2: lx + lw - half,
            y2: ly + half,
            rgb: penRgb,
            coordKey,
            clipKey
          },
          {
            _tag: "rect",
            x1: lx + half,
            y1: ly + lh - half,
            x2: lx + lw - half,
            y2: ly + lh + half,
            rgb: penRgb,
            coordKey,
            clipKey
          }
        )
      }
    }
  }
  return out
}

const clipBackdropEntry = (
  entry: BackdropEntry,
  clip: readonly [number, number, number, number] | undefined,
  coordKey: string,
  clipKey: string
): BackdropEntry | undefined => {
  if (clip === undefined) return entry
  const [cl, ct, cr, cb] = clip
  if (cl >= cr || ct >= cb) return undefined
  if (entry._tag === "unknown" && entry.x1 === undefined) {
    return { _tag: "unknown", x1: cl, y1: ct, x2: cr, y2: cb, coordKey, clipKey }
  }
  const x1 = Math.max(entry.x1!, cl)
  const y1 = Math.max(entry.y1!, ct)
  const x2 = Math.min(entry.x2!, cr)
  const y2 = Math.min(entry.y2!, cb)
  if (x1 >= x2 || y1 >= y2) return undefined
  return { ...entry, x1, y1, x2, y2 }
}

const effectiveClipRect = (state: DcState): readonly [number, number, number, number] | undefined => {
  let rect = state.clipOffX === 0 && state.clipOffY === 0 ? state.clipRect : undefined
  for (const mc of state.metaClips) {
    if (mc.clipRect !== undefined && mc.offX === 0 && mc.offY === 0) {
      rect = rect === undefined
        ? mc.clipRect
        : [
          Math.max(rect[0], mc.clipRect[0]),
          Math.max(rect[1], mc.clipRect[1]),
          Math.min(rect[2], mc.clipRect[2]),
          Math.min(rect[3], mc.clipRect[3])
        ]
    }
  }
  return rect
}

const svgElementBounds = (
  el: string
): { readonly x1: number; readonly y1: number; readonly x2: number; readonly y2: number } | undefined => {
  if (Str.includes("transform=")(el)) return undefined
  let pad = 0
  if (!Str.includes(`stroke="none"`)(el)) {
    const swm = /stroke-width="([^"]+)"/.exec(el)
    const sw = swm !== null ? Number(swm[1]) : 0
    if (Number.isFinite(sw) && sw > 0) {
      if (Str.includes(`stroke-linejoin="miter"`)(el)) {
        const mlm = /stroke-miterlimit="([^"]+)"/.exec(el)
        const ml = mlm !== null ? Number(mlm[1]) : 4
        pad = (sw / 2) * Math.max(1, Number.isFinite(ml) ? ml : 4)
      } else {
        pad = sw
      }
    }
  }
  const numAttr = (name: string): number | undefined => {
    const m = new RegExp(` ${name}="([^"]+)"`).exec(el)
    if (m === null) return undefined
    const v = Number(m[1])
    return Number.isFinite(v) ? v : undefined
  }
  if (Str.startsWith("<line ")(el)) {
    const x1 = numAttr("x1")
    const y1 = numAttr("y1")
    const x2 = numAttr("x2")
    const y2 = numAttr("y2")
    if (x1 === undefined || y1 === undefined || x2 === undefined || y2 === undefined) return undefined
    return {
      x1: Math.min(x1, x2) - pad,
      y1: Math.min(y1, y2) - pad,
      x2: Math.max(x1, x2) + pad,
      y2: Math.max(y1, y2) + pad
    }
  }
  if (Str.startsWith("<rect ")(el) || Str.startsWith("<image ")(el)) {
    const x = numAttr("x")
    const y = numAttr("y")
    const w = numAttr("width")
    const h = numAttr("height")
    if (x === undefined || y === undefined || w === undefined || h === undefined) return undefined
    const p = Str.startsWith("<image ")(el) ? 0 : pad
    return { x1: x - p, y1: y - p, x2: x + w + p, y2: y + h + p }
  }
  if (Str.startsWith("<ellipse ")(el)) {
    const cx = numAttr("cx")
    const cy = numAttr("cy")
    const rx = numAttr("rx")
    const ry = numAttr("ry")
    if (cx === undefined || cy === undefined || rx === undefined || ry === undefined) return undefined
    return { x1: cx - rx - pad, y1: cy - ry - pad, x2: cx + rx + pad, y2: cy + ry + pad }
  }
  if (Str.startsWith("<polyline ")(el) || Str.startsWith("<polygon ")(el)) {
    const pm = / points="([^"]+)"/.exec(el)
    if (pm === null) return undefined
    const numRe = /-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?/gi
    let minX = Infinity
    let minY = Infinity
    let maxX = -Infinity
    let maxY = -Infinity
    let m: RegExpExecArray | null
    let parity = 0
    while ((m = numRe.exec(pm[1]!)) !== null) {
      const v = Number(m[0])
      if (!Number.isFinite(v)) return undefined
      if (parity === 0) {
        if (v < minX) minX = v
        if (v > maxX) maxX = v
        parity = 1
      } else {
        if (v < minY) minY = v
        if (v > maxY) maxY = v
        parity = 0
      }
    }
    if (parity !== 0 || !Number.isFinite(minX)) return undefined
    return { x1: minX - pad, y1: minY - pad, x2: maxX + pad, y2: maxY + pad }
  }
  if (Str.startsWith("<path ")(el)) {
    const dm = / d="([^"]+)"/.exec(el)
    if (dm === null) return undefined
    const d = dm[1]!
    if (/[AaHhVvmlcqst]/.test(d)) return undefined
    const numRe = /-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?/gi
    let minX = Infinity
    let minY = Infinity
    let maxX = -Infinity
    let maxY = -Infinity
    let m: RegExpExecArray | null
    let parity = 0
    while ((m = numRe.exec(d)) !== null) {
      const v = Number(m[0])
      if (!Number.isFinite(v)) return undefined
      if (parity === 0) {
        if (v < minX) minX = v
        if (v > maxX) maxX = v
        parity = 1
      } else {
        if (v < minY) minY = v
        if (v > maxY) maxY = v
        parity = 0
      }
    }
    if (parity !== 0 || !Number.isFinite(minX)) return undefined
    return { x1: minX - pad, y1: minY - pad, x2: maxX + pad, y2: maxY + pad }
  }
  return undefined
}

const resolveBackdropRgb = (
  entries: ReadonlyArray<BackdropEntry>,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  coordKey: string,
  clipKey: string,
  clipRect?: readonly [number, number, number, number]
): number | undefined => {
  let qx1 = x1
  let qy1 = y1
  let qx2 = x2
  let qy2 = y2
  if (clipRect !== undefined) {
    qx1 = Math.max(qx1, clipRect[0])
    qy1 = Math.max(qy1, clipRect[1])
    qx2 = Math.min(qx2, clipRect[2])
    qy2 = Math.min(qy2, clipRect[3])
    if (qx1 >= qx2 || qy1 >= qy2) return undefined
  }
  for (let i = entries.length - 1; i >= 0; i--) {
    const e = entries[i]!
    if (e._tag === "unknown") {
      if (e.x1 === undefined || e.y1 === undefined || e.x2 === undefined || e.y2 === undefined) return undefined
      if (e.coordKey !== coordKey) return undefined
      if (e.x2 <= qx1 || e.x1 >= qx2 || e.y2 <= qy1 || e.y1 >= qy2) continue
      return undefined
    }
    if (e.coordKey !== coordKey) return undefined
    if (e.x2 <= qx1 || e.x1 >= qx2 || e.y2 <= qy1 || e.y1 >= qy2) continue
    if (e.clipKey !== "" && e.clipKey !== clipKey) return undefined
    if (e.x1 <= qx1 && e.y1 <= qy1 && e.x2 >= qx2 && e.y2 >= qy2) return e.rgb
    return undefined
  }
  return undefined
}

const ropFillResult = (
  dwRop: number,
  state: DcState,
  backdropRgb?: number
): { readonly fillAttr: string; readonly rgb: number | undefined } | undefined => {
  if (dwRop === 0x00000042) return { fillAttr: ` fill="#000000"`, rgb: 0x000000 }
  if (dwRop === 0x00ff0062) return { fillAttr: ` fill="#ffffff"`, rgb: 0xffffff }
  if (dwRop === 0x00f00021) {
    const rgb = state.brush.style === 1 ? undefined : parseHexRgb(state.brush.color)
    return { fillAttr: fillAttrs(state), rgb }
  }
  if (dwRop === 0x000f0001) {
    if (state.brush.style === 1 || state.brush.color === "none") return { fillAttr: ` fill="none"`, rgb: undefined }
    const brushRgb = parseHexRgb(state.brush.color)
    if (brushRgb === undefined) return { fillAttr: ` fill="${state.brush.color}"`, rgb: undefined }
    const inv = (brushRgb ^ 0xffffff) & 0xffffff
    return { fillAttr: ` fill="${rgbToHex(inv)}"`, rgb: inv }
  }
  if (dwRop === 0x00550009) {
    if (backdropRgb !== undefined) {
      const inv = (backdropRgb ^ 0xffffff) & 0xffffff
      return { fillAttr: ` fill="${rgbToHex(inv)}"`, rgb: inv }
    }
    return { fillAttr: ` fill="#ffffff" style="mix-blend-mode:difference"`, rgb: undefined }
  }
  if (dwRop === 0x005a0049) {
    const brushRgb = state.brush.style === 1 ? undefined : parseHexRgb(state.brush.color)
    if (backdropRgb !== undefined && brushRgb !== undefined) {
      const xorRgb = (backdropRgb ^ brushRgb) & 0xffffff
      return { fillAttr: ` fill="${rgbToHex(xorRgb)}"`, rgb: xorRgb }
    }
    return { fillAttr: `${fillAttrs(state)} style="mix-blend-mode:difference"`, rgb: undefined }
  }
  return undefined
}

const dibDimensions = (view: DataView, off: number, len: number): readonly [number, number] => {
  if (len < 12) return [0, 0]
  const hdrSize = view.getUint32(off, true)
  if (hdrSize === 12) return [view.getUint16(off + 4, true), view.getUint16(off + 6, true)]
  if (hdrSize >= 40) return [Math.abs(view.getInt32(off + 4, true)), Math.abs(view.getInt32(off + 8, true))]
  return [0, 0]
}

/** Wraps a raw Windows DIB (`BITMAPCOREHEADER` or `BITMAPINFOHEADER` + palette + bits) in a 14-byte BMP file header. */
const dibToBmpDataUrl = (dib: Uint8Array, bitsOffset?: number, invert?: boolean): string | undefined => {
  if (dib.length < 12) return undefined
  const view = new DataView(dib.buffer, dib.byteOffset, dib.byteLength)
  const headerSize = view.getUint32(0, true)
  const isCore = headerSize === 12
  if (!isCore && !Num.between(headerSize, { minimum: 40, maximum: dib.length })) return undefined
  const width = isCore ? view.getUint16(4, true) : Math.abs(view.getInt32(4, true))
  const height = isCore ? view.getUint16(6, true) : Math.abs(view.getInt32(8, true))
  const bitCount = isCore ? view.getUint16(10, true) : view.getUint16(14, true)
  const compression = isCore ? 0 : view.getUint32(16, true)
  const clrUsed = isCore ? 0 : view.getUint32(32, true)
  const palEntrySize = isCore ? 3 : 4
  const maskBytes = !isCore && compression === 3 && headerSize === 40 ? 12 : 0
  const paletteBytes = clrUsed > 0
    ? clrUsed * palEntrySize
    : bitCount <= 8
    ? (1 << bitCount) * palEntrySize
    : 0
  const relPixelOff = bitsOffset !== undefined ? bitsOffset : headerSize + maskBytes + paletteBytes
  const pixelOffset = 14 + relPixelOff
  const out = new Uint8Array(14 + dib.length)
  const outView = new DataView(out.buffer)
  out[0] = 0x42 // 'B'
  out[1] = 0x4d // 'M'
  outView.setUint32(2, out.length, true)
  outView.setUint32(10, pixelOffset, true)
  out.set(dib, 14)
  if (invert === true) {
    if (bitCount <= 8) {
      const palStart = 14 + headerSize
      const palEnd = Math.min(out.length, palStart + paletteBytes)
      for (let i = palStart; i + 2 < palEnd; i += palEntrySize) {
        out[i] = out[i]! ^ 0xff
        out[i + 1] = out[i + 1]! ^ 0xff
        out[i + 2] = out[i + 2]! ^ 0xff
      }
    } else if (compression === 0 && width > 0 && height > 0) {
      if (bitCount === 24) {
        const stride = (width * 3 + 3) & ~3
        for (let y = 0; y < height; y++) {
          const rowStart = pixelOffset + y * stride
          const rowEnd = Math.min(out.length, rowStart + width * 3)
          for (let i = rowStart; i < rowEnd; i++) out[i] = out[i]! ^ 0xff
        }
      } else if (bitCount === 32) {
        const rowBytes = width * 4
        for (let y = 0; y < height; y++) {
          const rowStart = pixelOffset + y * rowBytes
          const rowEnd = Math.min(out.length, rowStart + rowBytes)
          for (let i = rowStart; i + 2 < rowEnd; i += 4) {
            out[i] = out[i]! ^ 0xff
            out[i + 1] = out[i + 1]! ^ 0xff
            out[i + 2] = out[i + 2]! ^ 0xff
          }
        }
      } else if (bitCount === 16) {
        const stride = (width * 2 + 3) & ~3
        for (let y = 0; y < height; y++) {
          const rowStart = pixelOffset + y * stride
          const rowEnd = Math.min(out.length, rowStart + width * 2)
          for (let i = rowStart; i + 1 < rowEnd; i += 2) {
            out[i] = out[i]! ^ 0xff
            out[i + 1] = out[i + 1]! ^ 0x7f
          }
        }
      }
    } else if (compression === 3 && width > 0 && height > 0 && dib.length >= 52) {
      const rgbMask = (view.getUint32(40, true) | view.getUint32(44, true) | view.getUint32(48, true)) >>> 0
      if (bitCount === 16) {
        const mask16 = rgbMask & 0xffff
        const stride = (width * 2 + 3) & ~3
        for (let y = 0; y < height; y++) {
          const rowStart = pixelOffset + y * stride
          const rowEnd = Math.min(out.length, rowStart + width * 2)
          for (let i = rowStart; i + 1 < rowEnd; i += 2) {
            outView.setUint16(i, (outView.getUint16(i, true) ^ mask16) & 0xffff, true)
          }
        }
      } else if (bitCount === 32) {
        const rowBytes = width * 4
        for (let y = 0; y < height; y++) {
          const rowStart = pixelOffset + y * rowBytes
          const rowEnd = Math.min(out.length, rowStart + rowBytes)
          for (let i = rowStart; i + 3 < rowEnd; i += 4) {
            outView.setUint32(i, (outView.getUint32(i, true) ^ rgbMask) >>> 0, true)
          }
        }
      }
    }
  }
  return `data:image/bmp;base64,${Base64.encode(out)}`
}

const win1252Extra: Readonly<Record<number, number>> = {
  0x80: 0x20ac,
  0x82: 0x201a,
  0x83: 0x0192,
  0x84: 0x201e,
  0x85: 0x2026,
  0x86: 0x2020,
  0x87: 0x2021,
  0x88: 0x02c6,
  0x89: 0x2030,
  0x8a: 0x0160,
  0x8b: 0x2039,
  0x8c: 0x0152,
  0x8e: 0x017d,
  0x91: 0x2018,
  0x92: 0x2019,
  0x93: 0x201c,
  0x94: 0x201d,
  0x95: 0x2022,
  0x96: 0x2013,
  0x97: 0x2014,
  0x98: 0x02dc,
  0x99: 0x2122,
  0x9a: 0x0161,
  0x9b: 0x203a,
  0x9c: 0x0153,
  0x9e: 0x017e,
  0x9f: 0x0178
}

const isDbcsLead = (charSet: number | undefined, b: number): boolean => {
  if (charSet === 128) {
    return Num.between(b, { minimum: 0x81, maximum: 0x9f }) || Num.between(b, { minimum: 0xe0, maximum: 0xfc })
  }
  if (charSet === 129 || charSet === 134 || charSet === 136) {
    return Num.between(b, { minimum: 0x81, maximum: 0xfe })
  }
  return false
}

const charsetEncoding = (charSet: number | undefined): string | undefined => {
  switch (charSet) {
    case 128:
      return "shift_jis"
    case 129:
      return "euc-kr"
    case 134:
      return "gbk"
    case 136:
      return "big5"
    case 161:
      return "windows-1253"
    case 162:
      return "windows-1254"
    case 163:
      return "windows-1258"
    case 177:
      return "windows-1255"
    case 178:
      return "windows-1256"
    case 186:
      return "windows-1257"
    case 204:
      return "windows-1251"
    case 222:
      return "windows-874"
    case 238:
      return "windows-1250"
    default:
      return undefined
  }
}

const readNullTerminatedAscii = (
  bytes: Uint8Array,
  offset: number,
  maxLen: number,
  charSet?: number
): string => {
  const end = Math.min(bytes.length, offset + maxLen)
  let nullAt = end
  for (let i = offset; i < end; i++) {
    if (bytes[i] === 0) {
      nullAt = i
      break
    }
  }
  const enc = charsetEncoding(charSet)
  if (enc !== undefined) {
    try {
      return new TextDecoder(enc, { fatal: false }).decode(bytes.subarray(offset, nullAt))
    } catch {
      // Fall through to Windows-1252 if runtime lacks the encoding
    }
  }
  let out = ""
  for (let i = offset; i < nullAt; i++) {
    const c = bytes[i]!
    out += String.fromCharCode(win1252Extra[c] ?? c)
  }
  return out
}

const readUtf16Le = (bytes: Uint8Array, offset: number, chars: number): string => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let out = ""
  for (let i = 0; i < chars && offset + i * 2 + 2 <= bytes.length; i++) {
    const code = view.getUint16(offset + i * 2, true)
    if (code === 0) break
    out += String.fromCharCode(code)
  }
  return out
}

const textElement = (
  s: DcState,
  x: number,
  y: number,
  text: string,
  minStroke: number,
  dxLog?: ReadonlyArray<number>,
  dyLog?: ReadonlyArray<number>
): string => {
  if (
    text === "" ||
    (Str.trim(text) === "" && s.font.underline !== true && s.font.strikeout !== true && s.bkMode !== 2)
  ) return ""
  const trimmed = text
  const [px, py] = mapPt(s, x, y)
  const vxScale = Option.getOrElse(Num.divide(s.vex, s.wex), () => 1)
  const vyScale = Option.getOrElse(Num.divide(s.vey, s.wey), () => 1)
  const a = s.m11 * vxScale
  const b = s.m12 * vyScale
  const c = s.m21 * vxScale
  const d = s.m22 * vyScale
  const rad = -s.font.escapement * Math.PI / 1800
  const cos = Math.cos(rad)
  const sin = Math.sin(rad)
  const mA = a * cos + c * sin
  const mB = b * cos + d * sin
  const mC = -a * sin + c * cos
  const mD = -b * sin + d * cos
  const normScale = Math.hypot(mC, mD) || Math.hypot(mA, mB) || 1
  const nA = mA / normScale
  const nB = mB / normScale
  const nC = mC / normScale
  const nD = mD / normScale
  const isIdentity = Math.abs(nA - 1) < 1e-6 && Math.abs(nB) < 1e-6 && Math.abs(nC) < 1e-6 && Math.abs(nD - 1) < 1e-6
  const rawLogSize = Math.abs(s.font.height) || 12
  const size = Math.max(minStroke * 4, rawLogSize * normScale)
  const scaledDx = dxLog === undefined ? undefined : Arr.map(dxLog, (v) => v * normScale)
  const scaledDy = dyLog === undefined ? undefined : Arr.map(dyLog, (v) => v * normScale)
  const hAlign = s.textAlign & 0x06
  const alignFrac = hAlign === 0x06 ? 0.5 : hAlign === 0x02 ? 1 : 0
  let anchor = hAlign === 0x06 ? "middle" : hAlign === 0x02 ? "end" : "start"
  const vAlign = s.textAlign & 0x18
  const dy = vAlign === 0x18 ? 0 : vAlign === 0x08 ? -size * 0.2 : size * 0.85
  const ox = isIdentity ? px : 0
  const oy = isIdentity ? py : 0
  const weight = s.font.bold ? ` font-weight="bold"` : ""
  const style = s.font.italic ? ` font-style="italic"` : ""
  const family = s.font.family !== "" ? `${escaped(s.font.family)}, sans-serif` : "sans-serif"
  const matNum = (v: number): string => Math.abs(v) < 1e-12 ? "0" : String(Number(v.toPrecision(7)))
  const coordNum = isIdentity ? shown : matNum
  let xAttr = coordNum(ox)
  let yAttr = coordNum(oy + dy)
  const hasDx = scaledDx !== undefined && scaledDx.length >= trimmed.length && trimmed.length >= 1
  const hasDy = scaledDy !== undefined && scaledDy.length >= trimmed.length && trimmed.length >= 1 &&
    Arr.some(scaledDy, (v) => v !== 0)
  let startU = ox
  let startV = oy
  if (hasDx || hasDy) {
    let totalDx = 0
    let totalDy = 0
    if (scaledDx !== undefined) {
      for (let i = 0; i < scaledDx.length; i++) totalDx += scaledDx[i]!
    }
    if (scaledDy !== undefined) {
      for (let i = 0; i < scaledDy.length; i++) totalDy += scaledDy[i]!
    }
    startU = ox - totalDx * alignFrac
    startV = oy - totalDy * alignFrac
    anchor = "start"
    const xs: Array<string> = [coordNum(startU)]
    let curU = startU
    for (let i = 0; i < trimmed.length - 1; i++) {
      curU += scaledDx?.[i] ?? 0
      xs.push(coordNum(curU))
    }
    xAttr = Arr.join(xs, " ")
    if (hasDy) {
      const ys: Array<string> = [coordNum(startV + dy)]
      let curV = startV + dy
      for (let i = 0; i < trimmed.length - 1; i++) {
        curV += scaledDy?.[i] ?? 0
        ys.push(coordNum(curV))
      }
      yAttr = Arr.join(ys, " ")
    }
  }
  const decoParts: Array<string> = []
  if (s.font.underline === true) decoParts.push("underline")
  if (s.font.strikeout === true) decoParts.push("line-through")
  const deco = decoParts.length > 0 ? ` text-decoration="${Arr.join(decoParts, " ")}"` : ""
  let bgRect = ""
  if (s.bkMode === 2) {
    const bgH = size * 1.15
    if (hasDy) {
      const bgRects: Array<string> = []
      let curU = startU
      let curV = startV
      for (let i = 0; i < trimmed.length;) {
        const hi = Option.getOrElse(Str.charCodeAt(i)(trimmed), () => 0)
        const lo = Option.getOrElse(Str.charCodeAt(i + 1)(trimmed), () => 0)
        const isPair = i + 1 < trimmed.length &&
          Num.between(hi, { minimum: 0xd800, maximum: 0xdbff }) &&
          Num.between(lo, { minimum: 0xdc00, maximum: 0xdfff })
        const stepX = isPair
          ? (scaledDx?.[i] ?? 0) + (scaledDx?.[i + 1] ?? 0)
          : (scaledDx?.[i] ?? size * 0.6)
        const stepY = isPair
          ? (scaledDy?.[i] ?? 0) + (scaledDy?.[i + 1] ?? 0)
          : (scaledDy?.[i] ?? 0)
        const bw = Math.max(size * 0.6, Math.abs(stepX))
        if (bw > 0 && bgH > 0) {
          bgRects.push(
            `<rect x="${coordNum(curU)}" y="${coordNum(curV + dy - size * 0.85)}" width="${coordNum(bw)}" height="${
              coordNum(bgH)
            }" fill="${s.bkColor}" stroke="none"/>`
          )
        }
        curU += stepX
        curV += stepY
        i += isPair ? 2 : 1
      }
      bgRect = Arr.join(bgRects, "")
    } else if (scaledDx !== undefined && scaledDx.length > 0) {
      let curU = startU
      let minU = curU
      let maxU = curU
      for (let i = 0; i < trimmed.length; i++) {
        const step = scaledDx[i] ?? size * 0.6
        const gEnd = curU + Math.max(size * 0.6, step)
        if (curU < minU) minU = curU
        if (curU + step < minU) minU = curU + step
        if (gEnd > maxU) maxU = gEnd
        curU += step
      }
      const bgW = maxU - minU
      const bgY = oy + dy - size * 0.85
      if (bgW > 0 && bgH > 0) {
        bgRect = `<rect x="${coordNum(minU)}" y="${coordNum(bgY)}" width="${coordNum(bgW)}" height="${
          coordNum(bgH)
        }" fill="${s.bkColor}" stroke="none"/>`
      }
    } else {
      const bgW = Math.max(0, trimmed.length * size * 0.6)
      const bgX = ox - bgW * alignFrac
      const bgY = oy + dy - size * 0.85
      if (bgW > 0 && bgH > 0) {
        bgRect = `<rect x="${coordNum(bgX)}" y="${coordNum(bgY)}" width="${coordNum(bgW)}" height="${
          coordNum(bgH)
        }" fill="${s.bkColor}" stroke="none"/>`
      }
    }
  }
  const inner =
    `${bgRect}<text xml:space="preserve" x="${xAttr}" y="${yAttr}" fill="${s.textColor}" font-family="${family}" font-size="${
      shown(size)
    }" text-anchor="${anchor}"${weight}${style}${deco}>${escaped(trimmed)}</text>`
  return isIdentity
    ? inner
    : `<g transform="matrix(${matNum(nA)} ${matNum(nB)} ${matNum(nC)} ${matNum(nD)} ${shown(px)} ${
      shown(py)
    })">${inner}</g>`
}

const arcPathD = (
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  sx: number,
  sy: number,
  ex: number,
  ey: number,
  mode: "arc" | "pie" | "chord",
  clockwise = false
): string => {
  const a1 = Math.atan2((sy - cy) / Math.max(ry, 1e-6), (sx - cx) / Math.max(rx, 1e-6))
  const a2 = Math.atan2((ey - cy) / Math.max(ry, 1e-6), (ex - cx) / Math.max(rx, 1e-6))
  const x1 = cx + rx * Math.cos(a1)
  const y1 = cy + ry * Math.sin(a1)
  const x2 = cx + rx * Math.cos(a2)
  const y2 = cy + ry * Math.sin(a2)
  const sweep = clockwise ? 1 : 0
  let delta = clockwise ? a2 - a1 : a1 - a2
  while (delta <= 0) delta += Math.PI * 2
  const isFull = Math.abs(x1 - x2) < 1e-4 && Math.abs(y1 - y2) < 1e-4
  if (isFull) {
    const mx = cx - (x1 - cx)
    const my = cy - (y1 - cy)
    const full = `A${shown(rx)} ${shown(ry)} 0 1 ${sweep} ${shown(mx)} ${shown(my)}A${shown(rx)} ${
      shown(ry)
    } 0 1 ${sweep} ${shown(x1)} ${shown(y1)}`
    if (mode === "pie") return `M${shown(cx)} ${shown(cy)}L${shown(x1)} ${shown(y1)}${full}Z`
    if (mode === "chord") return `M${shown(x1)} ${shown(y1)}${full}Z`
    return `M${shown(x1)} ${shown(y1)}${full}`
  }
  const large = delta > Math.PI ? 1 : 0
  const arc = `A${shown(rx)} ${shown(ry)} 0 ${large} ${sweep} ${shown(x2)} ${shown(y2)}`
  if (mode === "pie") return `M${shown(cx)} ${shown(cy)}L${shown(x1)} ${shown(y1)}${arc}Z`
  if (mode === "chord") return `M${shown(x1)} ${shown(y1)}${arc}Z`
  return `M${shown(x1)} ${shown(y1)}${arc}`
}

const wrapClip = (markup: string, clipId: string | undefined, maskId?: string): string => {
  if (markup === "") return markup
  if (maskId !== undefined) return `<g mask="url(#${maskId})">${markup}</g>`
  if (clipId !== undefined) return `<g clip-path="url(#${clipId})">${markup}</g>`
  return markup
}

/** Decodes an Enhanced Metafile (EMF) into SVG. */
const decodeEmf = (bytes: Uint8Array): DecodedMetafile | undefined => {
  if (bytes.length < 88) return undefined
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (view.getUint32(0, true) !== 1 || view.getUint32(40, true) !== 0x464d4520) return undefined

  const bL = view.getInt32(8, true)
  const bT = view.getInt32(12, true)
  const bR = view.getInt32(16, true)
  const bB = view.getInt32(20, true)
  const fL = view.getInt32(24, true)
  const fT = view.getInt32(28, true)
  const fR = view.getInt32(32, true)
  const fB = view.getInt32(36, true)

  const vbX = bL
  const vbY = bT
  const vbW = Math.max(1, bR - bL)
  const vbH = Math.max(1, bB - bT)
  const rawDevX = view.getInt32(72, true)
  const rawDevY = view.getInt32(76, true)
  const rawMmX = view.getInt32(80, true)
  const rawMmY = view.getInt32(84, true)
  const devX = rawDevX > 0 && rawMmX > 0 ? rawDevX : 96
  const devY = rawDevY > 0 && rawMmY > 0 ? rawDevY : 96
  const mmX = rawDevX > 0 && rawMmX > 0 ? rawMmX : 25.4
  const mmY = rawDevY > 0 && rawMmY > 0 ? rawMmY : 25.4
  const widthPt = fR > fL ? (fR - fL) * 72 / 2540 : vbW * 0.75
  const heightPt = fB > fT ? (fB - fT) * 72 / 2540 : vbH * 0.75
  const minStroke = Math.max(vbW, vbH) / 1000

  let state = makeState()
  state.wex = vbW
  state.wey = vbH
  state.vex = vbW
  state.vey = vbH
  state.maskMinX = vbX
  state.maskMinY = vbY
  state.maskMaxX = vbX + vbW
  state.maskMaxY = vbY + vbH

  const adjustIsotropic = () => {
    if (state.mapMode !== 7 || state.wex === 0 || state.wey === 0) return
    const pxPerMmX = devX / mmX
    const pxPerMmY = devY / mmY
    const physX = Math.abs(state.vex / state.wex) / pxPerMmX
    const physY = Math.abs(state.vey / state.wey) / pxPerMmY
    if (physX > physY) {
      state.vex = Math.sign(state.vex || 1) * physY * pxPerMmX * Math.abs(state.wex)
    } else if (physY > physX) {
      state.vey = Math.sign(state.vey || 1) * physX * pxPerMmY * Math.abs(state.wey)
    }
  }
  const stack: Array<DcState> = []
  const objects = new Map<number, GdiObject>()
  const defs: Array<string> = []
  const body: Array<string> = []
  let clipCount = 0
  let inPath = false
  let pathAtCp = false
  let pathParts: Array<string> = []
  const pathArcTurns = new Map<
    string,
    {
      readonly ccwLoop: string
      readonly cwLoop: string
      readonly centerKey: string
      readonly cx: number
      readonly cy: number
      readonly ux: number
      readonly uy: number
      readonly vx: number
      readonly vy: number
      readonly area: number
      readonly orient: bigint
      turns: bigint
    }
  >()
  const pathDirectTurns = new Map<
    string,
    {
      readonly centerKey: string
      readonly cx: number
      readonly cy: number
      readonly ux: number
      readonly uy: number
      readonly vx: number
      readonly vy: number
      readonly area: number
      readonly orient: bigint
      turns: bigint
    }
  >()
  let pathDirectLoopCount = 0
  let pathArcPartsCount = 0
  const pathArcPartIndices = new Set<number>()
  let pathConnX0: number | undefined
  let pathConnY0: number | undefined
  let pathConnDx = 0
  let pathConnDy = 0
  let pathConnCollinear = true

  const applyClipLayer = (
    el: string,
    clipId: string | undefined,
    maskId: string | undefined,
    offX: number,
    offY: number
  ): string => {
    if (clipId === undefined && maskId === undefined) return el
    if (offX !== 0 || offY !== 0) {
      const inner = `<g transform="translate(${shown(-offX)} ${shown(-offY)})">${el}</g>`
      return `<g transform="translate(${shown(offX)} ${shown(offY)})">${wrapClip(inner, clipId, maskId)}</g>`
    }
    return wrapClip(el, clipId, maskId)
  }

  const emfBackdrops: Array<BackdropEntry> = []
  const emfClipKey = (): string => {
    const activeExact = (state.clipId === undefined && state.maskId === undefined) ||
      (state.clipRect !== undefined && state.maskId === undefined && state.clipOffX === 0 && state.clipOffY === 0)
    let allExact = activeExact
    if (allExact) {
      for (const mc of state.metaClips) {
        const mcExact = (mc.clipId === undefined && mc.maskId === undefined) ||
          (mc.clipRect !== undefined && mc.maskId === undefined && mc.offX === 0 && mc.offY === 0)
        if (!mcExact) {
          allExact = false
          break
        }
      }
    }
    if (allExact) return ""
    const parts: Array<string> = [
      `${state.clipId ?? ""}:${state.maskId ?? ""}:${state.clipOffX},${state.clipOffY}`
    ]
    for (const mc of state.metaClips) {
      parts.push(`${mc.clipId ?? ""}:${mc.maskId ?? ""}:${mc.offX},${mc.offY}`)
    }
    return Arr.join(parts, "|")
  }

  const emit = (el: string, backdrop?: SolidRect | ReadonlyArray<BackdropEntry>) => {
    if (el === "") return
    let out = applyClipLayer(el, state.clipId, state.maskId, state.clipOffX, state.clipOffY)
    for (let i = state.metaClips.length - 1; i >= 0; i--) {
      const mc = state.metaClips[i]!
      out = applyClipLayer(out, mc.clipId, mc.maskId, mc.offX, mc.offY)
    }
    body.push(out)
    const clipRect = effectiveClipRect(state)
    const clipKey = emfClipKey()
    const pushEntry = (entry: BackdropEntry) => {
      const clipped = clipBackdropEntry(entry, clipRect, "", clipKey)
      if (clipped !== undefined) emfBackdrops.push(clipped)
    }
    if (backdrop === undefined) {
      const b = svgElementBounds(el)
      pushEntry(
        b !== undefined
          ? { _tag: "unknown", x1: b.x1, y1: b.y1, x2: b.x2, y2: b.y2, coordKey: "", clipKey }
          : { _tag: "unknown" }
      )
    } else if ("x1" in backdrop) {
      pushEntry(
        backdrop.rgb !== undefined
          ? {
            _tag: "rect",
            x1: backdrop.x1,
            y1: backdrop.y1,
            x2: backdrop.x2,
            y2: backdrop.y2,
            rgb: backdrop.rgb,
            coordKey: "",
            clipKey
          }
          : {
            _tag: "unknown",
            x1: backdrop.x1,
            y1: backdrop.y1,
            x2: backdrop.x2,
            y2: backdrop.y2,
            coordKey: "",
            clipKey
          }
      )
    } else {
      for (const b of backdrop) pushEntry(b)
    }
  }

  const resetMaskBounds = () => {
    state.maskMinX = vbX
    state.maskMinY = vbY
    state.maskMaxX = vbX + vbW
    state.maskMaxY = vbY + vbH
  }

  const pathBounds = (d: string): readonly [number, number, number, number] | undefined => {
    let minX = Infinity
    let minY = Infinity
    let maxX = -Infinity
    let maxY = -Infinity
    const add = (x: number, y: number) => {
      if (!Number.isFinite(x) || !Number.isFinite(y)) return
      if (x < minX) minX = x
      if (x > maxX) maxX = x
      if (y < minY) minY = y
      if (y > maxY) maxY = y
    }
    const re = /([MLCAZ])([^MLCAZ]*)/gi
    let m: RegExpExecArray | null
    while ((m = re.exec(d)) !== null) {
      const cmd = Str.toUpperCase(m[1]!)
      if (cmd === "Z") continue
      const nums = Arr.map(Arr.filter(Str.split(/[\s,]+/)(Str.trim(m[2]!)), Str.isNonEmpty), Number)
      if (cmd === "A") {
        for (let i = 0; i + 6 < nums.length; i += 7) {
          const rx = Math.abs(nums[i]!) * 2
          const ry = Math.abs(nums[i + 1]!) * 2
          const ex = nums[i + 5]!
          const ey = nums[i + 6]!
          add(ex - rx, ey - ry)
          add(ex + rx, ey + ry)
        }
      } else {
        for (let i = 0; i + 1 < nums.length; i += 2) add(nums[i]!, nums[i + 1]!)
      }
    }
    return Number.isFinite(minX) ? [minX, minY, maxX, maxY] : undefined
  }

  let globalMaskMinX = vbX
  let globalMaskMinY = vbY
  let globalMaskMaxX = vbX + vbW
  let globalMaskMaxY = vbY + vbH
  let totalEmfClipOffX = 0
  let totalEmfClipOffY = 0

  const expandMaskBounds = (d: string): readonly [number, number, number, number] => {
    let mx = Math.min(state.maskMinX, vbX - state.clipOffX)
    let my = Math.min(state.maskMinY, vbY - state.clipOffY)
    let mr = Math.max(state.maskMaxX, vbX + vbW - state.clipOffX)
    let mb = Math.max(state.maskMaxY, vbY + vbH - state.clipOffY)
    const pb = pathBounds(d)
    if (pb !== undefined) {
      mx = Math.min(mx, pb[0] - state.clipOffX)
      my = Math.min(my, pb[1] - state.clipOffY)
      mr = Math.max(mr, pb[2] - state.clipOffX)
      mb = Math.max(mb, pb[3] - state.clipOffY)
    }
    state.maskMinX = mx
    state.maskMinY = my
    state.maskMaxX = mr
    state.maskMaxY = mb
    globalMaskMinX = Math.min(globalMaskMinX, mx)
    globalMaskMinY = Math.min(globalMaskMinY, my)
    globalMaskMaxX = Math.max(globalMaskMaxX, mr)
    globalMaskMaxY = Math.max(globalMaskMaxY, mb)
    return [mx, my, mr - mx, mb - my]
  }

  const maskOpen = (id: string, _mx: number, _my: number, _mw: number, _mh: number): string =>
    `<mask id="${id}" maskUnits="userSpaceOnUse" x="__MX__" y="__MY__" width="__MW__" height="__MH__">`

  const maskRect = (_mx: number, _my: number, _mw: number, _mh: number, fill: string, extra = ""): string =>
    `<rect x="__MX__" y="__MY__" width="__MW__" height="__MH__" fill="${fill}"${extra}/>`

  const applyEmfClip = (d: string, rule: "nonzero" | "evenodd", iMode: number) => {
    if (d === "") return
    // Simple COPY or AND when not yet using a mask stays as a lightweight <clipPath>
    if (iMode === 5) {
      const id = `c${clipCount++}`
      defs.push(`<clipPath id="${id}"><path clip-rule="${rule}" d="${d}"/></clipPath>`)
      state.clipId = id
      state.maskId = undefined
      state.clipRect = undefined
      state.clipOffX = 0
      state.clipOffY = 0
      resetMaskBounds()
      expandMaskBounds(d)
      return
    }
    if (state.maskId === undefined && state.clipId === undefined) {
      if (iMode === 2) return // RGN_OR with unrestricted canvas stays unrestricted
      if (iMode === 3 || iMode === 4) {
        // RGN_XOR or RGN_DIFF against unrestricted canvas = Canvas \ P
        const id = `m${clipCount++}`
        resetMaskBounds()
        const [mx, my, mw, mh] = expandMaskBounds(d)
        defs.push(
          `${maskOpen(id, mx, my, mw, mh)}${
            maskRect(mx, my, mw, mh, "#ffffff")
          }<path fill="#000000" fill-rule="${rule}" d="${d}"/></mask>`
        )
        state.maskId = id
        state.clipId = undefined
        state.clipRect = undefined
        state.clipOffX = 0
        state.clipOffY = 0
        return
      }
      const id = `c${clipCount++}`
      defs.push(`<clipPath id="${id}"><path clip-rule="${rule}" d="${d}"/></clipPath>`)
      state.clipId = id
      state.clipRect = undefined
      state.clipOffX = 0
      state.clipOffY = 0
      resetMaskBounds()
      expandMaskBounds(d)
      return
    }
    const tx = state.clipOffX !== 0 || state.clipOffY !== 0
      ? ` transform="translate(${shown(-state.clipOffX)} ${shown(-state.clipOffY)})"`
      : ""
    if (iMode === 1 && state.maskId === undefined && state.clipId !== undefined) {
      const id = `c${clipCount++}`
      defs.push(
        `<clipPath id="${id}" clip-path="url(#${state.clipId})"><path clip-rule="${rule}"${tx} d="${d}"/></clipPath>`
      )
      state.clipId = id
      state.clipRect = undefined
      return
    }
    // Lift any existing <clipPath> into a <mask> so AND/OR/XOR/DIFF compose with 100% accuracy.
    // Pending clip offsets distribute over boolean ops: T(dx,dy)(M) op P = T(dx,dy)(M op T(-dx,-dy)(P)).
    const [mx, my, mw, mh] = expandMaskBounds(d)
    let prevMask = state.maskId
    if (prevMask === undefined && state.clipId !== undefined) {
      const liftId = `m${clipCount++}`
      defs.push(
        `${maskOpen(liftId, mx, my, mw, mh)}${
          maskRect(mx, my, mw, mh, "#ffffff", ` clip-path="url(#${state.clipId})"`)
        }</mask>`
      )
      prevMask = liftId
    }
    if (prevMask === undefined) return
    const white = `<path fill="#ffffff" fill-rule="${rule}"${tx} d="${d}"/>`
    const black = `<path fill="#000000" fill-rule="${rule}"${tx} d="${d}"/>`
    const id = `m${clipCount++}`
    if (iMode === 1) {
      // RGN_AND: prev ∩ P
      defs.push(`${maskOpen(id, mx, my, mw, mh)}<g mask="url(#${prevMask})">${white}</g></mask>`)
    } else if (iMode === 2) {
      // RGN_OR: prev ∪ P
      defs.push(
        `${maskOpen(id, mx, my, mw, mh)}${
          maskRect(mx, my, mw, mh, "#ffffff", ` mask="url(#${prevMask})"`)
        }${white}</mask>`
      )
    } else if (iMode === 4) {
      // RGN_DIFF: prev \ P
      defs.push(
        `${maskOpen(id, mx, my, mw, mh)}${
          maskRect(mx, my, mw, mh, "#ffffff", ` mask="url(#${prevMask})"`)
        }${black}</mask>`
      )
    } else if (iMode === 3) {
      // RGN_XOR: (prev \ P) ∪ (P \ prev)
      const invId = `m${clipCount++}`
      defs.push(
        `${maskOpen(invId, mx, my, mw, mh)}${maskRect(mx, my, mw, mh, "#ffffff")}${
          maskRect(mx, my, mw, mh, "#000000", ` mask="url(#${prevMask})"`)
        }</mask>`
      )
      defs.push(
        `${maskOpen(id, mx, my, mw, mh)}<g mask="url(#${prevMask})">${
          maskRect(mx, my, mw, mh, "#ffffff")
        }${black}</g><g mask="url(#${invId})">${white}</g></mask>`
      )
    } else {
      return
    }
    state.maskId = id
    state.clipId = undefined
    state.clipRect = undefined
  }

  const readPts = (
    off: number,
    count: number,
    is16: boolean,
    limit: number
  ): ReadonlyArray<readonly [number, number]> => {
    const pts: Array<readonly [number, number]> = []
    const step = is16 ? 4 : 8
    const maxEnd = Math.min(bytes.length, limit)
    for (let i = 0; i < count && off + (i + 1) * step <= maxEnd; i++) {
      const x = is16 ? view.getInt16(off + i * 4, true) : view.getInt32(off + i * 8, true)
      const y = is16 ? view.getInt16(off + i * 4 + 2, true) : view.getInt32(off + i * 8 + 4, true)
      pts.push(mapPt(state, x, y))
    }
    return pts
  }

  const polyD = (pts: ReadonlyArray<readonly [number, number]>, close: boolean): string => {
    if (pts.length === 0) return ""
    const segs = [`M${shown(pts[0]![0])} ${shown(pts[0]![1])}`]
    for (let i = 1; i < pts.length; i++) segs.push(`L${shown(pts[i]![0])} ${shown(pts[i]![1])}`)
    if (close) segs.push("Z")
    return Arr.join(segs, "")
  }

  const bezierD = (
    pts: ReadonlyArray<readonly [number, number]>,
    fromCurrent: boolean,
    continuePath = false
  ): string => {
    if (pts.length === 0) return ""
    const segs: Array<string> = []
    let i = 0
    if (fromCurrent) {
      if (!continuePath) {
        const [sx, sy] = mapPt(state, state.cx, state.cy)
        segs.push(`M${shown(sx)} ${shown(sy)}`)
      }
    } else {
      segs.push(`M${shown(pts[0]![0])} ${shown(pts[0]![1])}`)
      i = 1
    }
    for (; i + 2 < pts.length; i += 3) {
      segs.push(
        `C${shown(pts[i]![0])} ${shown(pts[i]![1])} ${shown(pts[i + 1]![0])} ${shown(pts[i + 1]![1])} ${
          shown(pts[i + 2]![0])
        } ${shown(pts[i + 2]![1])}`
      )
    }
    return Arr.join(segs, "")
  }

  let off = 0
  let safety = 0
  while (off + 8 <= bytes.length && safety++ < 200_000) {
    const rtype = view.getUint32(off, true)
    const rsize = view.getUint32(off + 4, true)
    if (rsize < 8 || off + rsize > bytes.length) break
    const end = off + rsize

    switch (rtype) {
      case 14: // EMR_EOF
        off = bytes.length
        continue
      case 17: // EMR_SETMAPMODE
        if (rsize >= 12) {
          state.mapMode = view.getUint32(off + 8, true)
          if (state.mapMode === 1) {
            state.wex = 1
            state.wey = 1
            state.vex = 1
            state.vey = 1
          } else if (state.mapMode === 2) {
            state.wex = mmX * 10
            state.wey = mmY * 10
            state.vex = devX
            state.vey = -devY
          } else if (state.mapMode === 3) {
            state.wex = mmX * 100
            state.wey = mmY * 100
            state.vex = devX
            state.vey = -devY
          } else if (state.mapMode === 4) {
            state.wex = mmX * 100 / 25.4
            state.wey = mmY * 100 / 25.4
            state.vex = devX
            state.vey = -devY
          } else if (state.mapMode === 5) {
            state.wex = mmX * 1000 / 25.4
            state.wey = mmY * 1000 / 25.4
            state.vex = devX
            state.vey = -devY
          } else if (state.mapMode === 6) {
            state.wex = mmX * 1440 / 25.4
            state.wey = mmY * 1440 / 25.4
            state.vex = devX
            state.vey = -devY
          }
        }
        break
      case 9: // EMR_SETWINDOWEXTEX
        if (rsize >= 16 && (state.mapMode === 7 || state.mapMode === 8)) {
          state.wex = view.getInt32(off + 8, true)
          state.wey = view.getInt32(off + 12, true)
          if (!state.hasViewportExt) {
            state.vex = state.wex
            state.vey = state.wey
          } else {
            adjustIsotropic()
          }
        }
        break
      case 10: // EMR_SETWINDOWORGEX
        if (rsize >= 16) {
          state.wx = view.getInt32(off + 8, true)
          state.wy = view.getInt32(off + 12, true)
        }
        break
      case 11: // EMR_SETVIEWPORTEXTEX
        if (rsize >= 16 && (state.mapMode === 7 || state.mapMode === 8)) {
          state.vex = view.getInt32(off + 8, true)
          state.vey = view.getInt32(off + 12, true)
          state.hasViewportExt = true
          adjustIsotropic()
        }
        break
      case 31: // EMR_SCALEVIEWPORTEXTEX
        if (rsize >= 24 && (state.mapMode === 7 || state.mapMode === 8)) {
          const xNum = view.getInt32(off + 8, true)
          const xDen = view.getInt32(off + 12, true)
          const yNum = view.getInt32(off + 16, true)
          const yDen = view.getInt32(off + 20, true)
          if (xNum !== 0 && xDen !== 0) state.vex = (state.vex * xNum) / xDen
          if (yNum !== 0 && yDen !== 0) state.vey = (state.vey * yNum) / yDen
          state.hasViewportExt = true
          adjustIsotropic()
        }
        break
      case 32: // EMR_SCALEWINDOWEXTEX
        if (rsize >= 24 && (state.mapMode === 7 || state.mapMode === 8)) {
          const xNum = view.getInt32(off + 8, true)
          const xDen = view.getInt32(off + 12, true)
          const yNum = view.getInt32(off + 16, true)
          const yDen = view.getInt32(off + 20, true)
          if (xNum !== 0 && xDen !== 0) state.wex = (state.wex * xNum) / xDen
          if (yNum !== 0 && yDen !== 0) state.wey = (state.wey * yNum) / yDen
          adjustIsotropic()
        }
        break
      case 12: // EMR_SETVIEWPORTORGEX
        if (rsize >= 16) {
          state.vx = view.getInt32(off + 8, true)
          state.vy = view.getInt32(off + 12, true)
        }
        break
      case 18: // EMR_SETBKMODE
        if (rsize >= 12) state.bkMode = view.getUint32(off + 8, true)
        break
      case 19: // EMR_SETPOLYFILLMODE
        if (rsize >= 12) state.polyFillMode = view.getUint32(off + 8, true)
        break
      case 22: // EMR_SETTEXTALIGN
        if (rsize >= 12) state.textAlign = view.getUint32(off + 8, true)
        break
      case 24: // EMR_SETTEXTCOLOR
        if (rsize >= 12) state.textColor = colorRef(view.getUint32(off + 8, true))
        break
      case 25: // EMR_SETBKCOLOR
        if (rsize >= 12) state.bkColor = colorRef(view.getUint32(off + 8, true))
        break
      case 27: // EMR_MOVETOEX
        if (rsize >= 16) {
          state.cx = view.getInt32(off + 8, true)
          state.cy = view.getInt32(off + 12, true)
          if (inPath) {
            const [px, py] = mapPt(state, state.cx, state.cy)
            pathParts.push(`M${shown(px)} ${shown(py)}`)
            pathArcPartsCount++
            pathArcPartIndices.add(pathParts.length - 1)
            pathAtCp = true
            pathConnX0 = px
            pathConnY0 = py
            pathConnDx = 0
            pathConnDy = 0
          }
        }
        break
      case 33: // EMR_SAVEDC
        stack.push(cloneState(state))
        break
      case 34: // EMR_RESTOREDC
        if (rsize >= 12) {
          const saved = view.getInt32(off + 8, true)
          const idx = saved < 0 ? stack.length + saved : saved - 1
          if (idx >= 0 && idx < stack.length) {
            state = cloneState(stack[idx]!)
            stack.length = idx
          }
        }
        break
      case 35: // EMR_SETWORLDTRANSFORM
        if (rsize >= 32) {
          state.m11 = view.getFloat32(off + 8, true)
          state.m12 = view.getFloat32(off + 12, true)
          state.m21 = view.getFloat32(off + 16, true)
          state.m22 = view.getFloat32(off + 20, true)
          state.dx = view.getFloat32(off + 24, true)
          state.dy = view.getFloat32(off + 28, true)
        }
        break
      case 36: // EMR_MODIFYWORLDTRANSFORM
        if (rsize >= 36) {
          const m11 = view.getFloat32(off + 8, true)
          const m12 = view.getFloat32(off + 12, true)
          const m21 = view.getFloat32(off + 16, true)
          const m22 = view.getFloat32(off + 20, true)
          const dx = view.getFloat32(off + 24, true)
          const dy = view.getFloat32(off + 28, true)
          const mode = view.getUint32(off + 32, true)
          if (mode === 1) {
            state.m11 = 1
            state.m12 = 0
            state.m21 = 0
            state.m22 = 1
            state.dx = 0
            state.dy = 0
          } else if (mode === 2) {
            const [a, b, c, d, e, f] = [state.m11, state.m12, state.m21, state.m22, state.dx, state.dy]
            state.m11 = m11 * a + m12 * c
            state.m12 = m11 * b + m12 * d
            state.m21 = m21 * a + m22 * c
            state.m22 = m21 * b + m22 * d
            state.dx = dx * a + dy * c + e
            state.dy = dx * b + dy * d + f
          } else if (mode === 3) {
            const [a, b, c, d, e, f] = [state.m11, state.m12, state.m21, state.m22, state.dx, state.dy]
            state.m11 = a * m11 + b * m21
            state.m12 = a * m12 + b * m22
            state.m21 = c * m11 + d * m21
            state.m22 = c * m12 + d * m22
            state.dx = e * m11 + f * m21 + dx
            state.dy = e * m12 + f * m22 + dy
          } else if (mode === 4) {
            state.m11 = m11
            state.m12 = m12
            state.m21 = m21
            state.m22 = m22
            state.dx = dx
            state.dy = dy
          }
        }
        break
      case 37: // EMR_SELECTOBJECT
        if (rsize >= 12) {
          const h = view.getUint32(off + 8, true)
          const obj = (h & 0x80000000) !== 0 ? stockObjects[h & 0x7fffffff] : objects.get(h)
          if (obj?._tag === "Pen") state.pen = obj
          else if (obj?._tag === "Brush") state.brush = obj
          else if (obj?._tag === "Font") state.font = obj
        }
        break
      case 38: // EMR_CREATEPEN
        if (rsize >= 28) {
          const ih = view.getUint32(off + 8, true)
          const style = view.getUint32(off + 12, true)
          const width = view.getInt32(off + 16, true)
          const color = colorRef(view.getUint32(off + 24, true))
          objects.set(ih, { _tag: "Pen", style, width, color, cosmetic: width === 0 })
        }
        break
      case 95: // EMR_EXTCREATEPEN
        if (rsize >= 52) {
          const ih = view.getUint32(off + 8, true)
          const style = view.getUint32(off + 28, true)
          const width = view.getUint32(off + 32, true)
          const color = colorRef(view.getUint32(off + 40, true))
          const numEntries = view.getUint32(off + 48, true)
          let dash: Array<number> | undefined
          if ((style & 0x0f) === 7 && numEntries > 0) {
            const avail = Math.min(numEntries, Math.floor(Math.max(0, end - (off + 52)) / 4))
            if (avail > 0) {
              dash = []
              for (let i = 0; i < avail; i++) dash.push(view.getUint32(off + 52 + i * 4, true))
            }
          }
          objects.set(ih, {
            _tag: "Pen",
            style,
            width,
            color,
            cosmetic: (style & 0x000f0000) === 0 || width === 0,
            dash
          })
        }
        break
      case 39: // EMR_CREATEBRUSHINDIRECT
        if (rsize >= 24) {
          const ih = view.getUint32(off + 8, true)
          const style = view.getUint32(off + 12, true)
          const color = colorRef(view.getUint32(off + 16, true))
          objects.set(ih, { _tag: "Brush", style, color })
        }
        break
      case 82: // EMR_EXTCREATEFONTINDIRECTW
        if (rsize >= 104) {
          const ih = view.getUint32(off + 8, true)
          const height = view.getInt32(off + 12, true)
          const escapement = view.getInt32(off + 20, true)
          const weight = view.getInt32(off + 28, true)
          const italic = bytes[off + 32] !== 0
          const underline = bytes[off + 33] !== 0
          const strikeout = bytes[off + 34] !== 0
          const charSet = bytes[off + 35]
          const family = readUtf16Le(bytes, off + 40, Math.min(32, Math.floor(Math.max(0, end - (off + 40)) / 2)))
          objects.set(ih, {
            _tag: "Font",
            height,
            family,
            bold: weight >= 600,
            italic,
            underline,
            strikeout,
            escapement,
            charSet
          })
        }
        break
      case 40: // EMR_DELETEOBJECT
        if (rsize >= 12) objects.delete(view.getUint32(off + 8, true))
        break
      case 54: // EMR_LINETO
        if (rsize >= 16) {
          const nx = view.getInt32(off + 8, true)
          const ny = view.getInt32(off + 12, true)
          const [x1, y1] = mapPt(state, state.cx, state.cy)
          const [x2, y2] = mapPt(state, nx, ny)
          state.cx = nx
          state.cy = ny
          if (inPath) {
            if (!pathAtCp) pathParts.push(`M${shown(x1)} ${shown(y1)}`)
            pathParts.push(`L${shown(x2)} ${shown(y2)}`)
            pathAtCp = true
          } else {
            emit(
              `<path fill="none"${strokeAttrs(state, minStroke)} d="M${shown(x1)} ${shown(y1)}L${shown(x2)} ${
                shown(y2)
              }"/>`
            )
          }
        }
        break
      case 42: // EMR_ELLIPSE
      case 43: // EMR_RECTANGLE
      case 44: // EMR_ROUNDRECT
        if (rsize >= 24) {
          const rawL = view.getInt32(off + 8, true)
          const rawT = view.getInt32(off + 12, true)
          const rawR = view.getInt32(off + 16, true)
          const rawB = view.getInt32(off + 20, true)
          const rotated = state.m12 !== 0 || state.m21 !== 0
          const det = (state.m11 * state.m22 - state.m12 * state.m21) *
            (state.vex / (state.wex || 1)) * (state.vey / (state.wey || 1))
          const logicalCw = state.arcDirection === 2
          if (rotated) {
            const l = Math.min(rawL, rawR)
            const r = Math.max(rawL, rawR)
            const t = Math.min(rawT, rawB)
            const b = Math.max(rawT, rawB)
            const p0 = mapPt(state, l, t)
            const p1 = mapPt(state, r, t)
            const p2 = mapPt(state, r, b)
            const p3 = mapPt(state, l, b)
            let d: string
            if (rtype === 42) {
              const k = 0.5522847498
              const cx = (l + r) / 2
              const cy = (t + b) / 2
              const rx = (r - l) / 2
              const ry = (logicalCw ? 1 : -1) * (b - t) / 2
              const m = (x: number, y: number) => mapPt(state, x, y)
              const [a0, a1] = m(cx + rx, cy)
              const [c1x, c1y] = m(cx + rx, cy + ry * k)
              const [c2x, c2y] = m(cx + rx * k, cy + ry)
              const [b0, b1] = m(cx, cy + ry)
              const [c3x, c3y] = m(cx - rx * k, cy + ry)
              const [c4x, c4y] = m(cx - rx, cy + ry * k)
              const [d0, d1] = m(cx - rx, cy)
              const [c5x, c5y] = m(cx - rx, cy - ry * k)
              const [c6x, c6y] = m(cx - rx * k, cy - ry)
              const [e0, e1] = m(cx, cy - ry)
              const [c7x, c7y] = m(cx + rx * k, cy - ry)
              const [c8x, c8y] = m(cx + rx, cy - ry * k)
              d = `M${shown(a0)} ${shown(a1)}C${shown(c1x)} ${shown(c1y)} ${shown(c2x)} ${shown(c2y)} ${shown(b0)} ${
                shown(b1)
              }C${shown(c3x)} ${shown(c3y)} ${shown(c4x)} ${shown(c4y)} ${shown(d0)} ${shown(d1)}C${shown(c5x)} ${
                shown(c5y)
              } ${shown(c6x)} ${shown(c6y)} ${shown(e0)} ${shown(e1)}C${shown(c7x)} ${shown(c7y)} ${shown(c8x)} ${
                shown(c8y)
              } ${shown(a0)} ${shown(a1)}Z`
            } else if (rtype === 44 && rsize >= 32) {
              const rx = Math.min((r - l) / 2, Math.abs(view.getInt32(off + 24, true)) / 2)
              const ry = Math.min((b - t) / 2, Math.abs(view.getInt32(off + 28, true)) / 2)
              if (rx > 0 || ry > 0) {
                const k = 0.5522847498
                const m = (x: number, y: number) => mapPt(state, x, y)
                const [s0, s1] = m(l + rx, t)
                const [e0, e1] = m(r - rx, t)
                const [c1x, c1y] = m(r - rx + rx * k, t)
                const [c2x, c2y] = m(r, t + ry - ry * k)
                const [f0, f1] = m(r, t + ry)
                const [g0, g1] = m(r, b - ry)
                const [c3x, c3y] = m(r, b - ry + ry * k)
                const [c4x, c4y] = m(r - rx + rx * k, b)
                const [h0, h1] = m(r - rx, b)
                const [j0, j1] = m(l + rx, b)
                const [c5x, c5y] = m(l + rx - rx * k, b)
                const [c6x, c6y] = m(l, b - ry + ry * k)
                const [n0, n1] = m(l, b - ry)
                const [q0, q1] = m(l, t + ry)
                const [c7x, c7y] = m(l, t + ry - ry * k)
                const [c8x, c8y] = m(l + rx - rx * k, t)
                d = logicalCw
                  ? `M${shown(s0)} ${shown(s1)}L${shown(e0)} ${shown(e1)}C${shown(c1x)} ${shown(c1y)} ${shown(c2x)} ${
                    shown(c2y)
                  } ${shown(f0)} ${shown(f1)}L${shown(g0)} ${shown(g1)}C${shown(c3x)} ${shown(c3y)} ${shown(c4x)} ${
                    shown(c4y)
                  } ${shown(h0)} ${shown(h1)}L${shown(j0)} ${shown(j1)}C${shown(c5x)} ${shown(c5y)} ${shown(c6x)} ${
                    shown(c6y)
                  } ${shown(n0)} ${shown(n1)}L${shown(q0)} ${shown(q1)}C${shown(c7x)} ${shown(c7y)} ${shown(c8x)} ${
                    shown(c8y)
                  } ${shown(s0)} ${shown(s1)}Z`
                  : `M${shown(s0)} ${shown(s1)}C${shown(c8x)} ${shown(c8y)} ${shown(c7x)} ${shown(c7y)} ${shown(q0)} ${
                    shown(q1)
                  }L${shown(n0)} ${shown(n1)}C${shown(c6x)} ${shown(c6y)} ${shown(c5x)} ${shown(c5y)} ${shown(j0)} ${
                    shown(j1)
                  }L${shown(h0)} ${shown(h1)}C${shown(c4x)} ${shown(c4y)} ${shown(c3x)} ${shown(c3y)} ${shown(g0)} ${
                    shown(g1)
                  }L${shown(f0)} ${shown(f1)}C${shown(c2x)} ${shown(c2y)} ${shown(c1x)} ${shown(c1y)} ${shown(e0)} ${
                    shown(e1)
                  }L${shown(s0)} ${shown(s1)}Z`
              } else {
                d = logicalCw
                  ? `M${shown(p0[0])} ${shown(p0[1])}L${shown(p1[0])} ${shown(p1[1])}L${shown(p2[0])} ${shown(p2[1])}L${
                    shown(p3[0])
                  } ${shown(p3[1])}Z`
                  : `M${shown(p0[0])} ${shown(p0[1])}L${shown(p3[0])} ${shown(p3[1])}L${shown(p2[0])} ${shown(p2[1])}L${
                    shown(p1[0])
                  } ${shown(p1[1])}Z`
              }
            } else {
              d = logicalCw
                ? `M${shown(p0[0])} ${shown(p0[1])}L${shown(p1[0])} ${shown(p1[1])}L${shown(p2[0])} ${shown(p2[1])}L${
                  shown(p3[0])
                } ${shown(p3[1])}Z`
                : `M${shown(p0[0])} ${shown(p0[1])}L${shown(p3[0])} ${shown(p3[1])}L${shown(p2[0])} ${shown(p2[1])}L${
                  shown(p1[0])
                } ${shown(p1[1])}Z`
            }
            if (inPath) {
              pathAtCp = false
              pathParts.push(d)
            } else {
              emit(`<path${fillAttrs(state)}${strokeAttrs(state, minStroke)} d="${d}"/>`)
            }
            break
          }
          const [x1, y1] = mapPt(state, rawL, rawT)
          const [x2, y2] = mapPt(state, rawR, rawB)
          const lx = Math.min(x1, x2)
          const ly = Math.min(y1, y2)
          const lw = Math.abs(x2 - x1)
          const lh = Math.abs(y2 - y1)
          if (inPath) {
            pathAtCp = false
            const devCw = logicalCw !== (det < 0)
            const sweep = devCw ? 1 : 0
            if (rtype === 42) {
              const cx = lx + lw / 2
              const cy = ly + lh / 2
              const rx = lw / 2
              const ry = lh / 2
              pathParts.push(
                `M${shown(cx + rx)} ${shown(cy)}A${shown(rx)} ${shown(ry)} 0 1 ${sweep} ${shown(cx - rx)} ${
                  shown(cy)
                }A${shown(rx)} ${shown(ry)} 0 1 ${sweep} ${shown(cx + rx)} ${shown(cy)}Z`
              )
            } else {
              const sxAxis = Math.abs(state.m11 * (state.vex / (state.wex || 1)))
              const syAxis = Math.abs(state.m22 * (state.vey / (state.wey || 1)))
              const rx = rtype === 44 && rsize >= 32
                ? Math.min(lw / 2, Math.abs(view.getInt32(off + 24, true)) * sxAxis / 2)
                : 0
              const ry = rtype === 44 && rsize >= 32
                ? Math.min(lh / 2, Math.abs(view.getInt32(off + 28, true)) * syAxis / 2)
                : 0
              if (rx > 0 || ry > 0) {
                pathParts.push(
                  devCw
                    ? `M${shown(lx + rx)} ${shown(ly)}L${shown(lx + lw - rx)} ${shown(ly)}A${shown(rx)} ${
                      shown(ry)
                    } 0 0 1 ${shown(lx + lw)} ${shown(ly + ry)}L${shown(lx + lw)} ${shown(ly + lh - ry)}A${shown(rx)} ${
                      shown(ry)
                    } 0 0 1 ${shown(lx + lw - rx)} ${shown(ly + lh)}L${shown(lx + rx)} ${shown(ly + lh)}A${shown(rx)} ${
                      shown(ry)
                    } 0 0 1 ${shown(lx)} ${shown(ly + lh - ry)}L${shown(lx)} ${shown(ly + ry)}A${shown(rx)} ${
                      shown(ry)
                    } 0 0 1 ${shown(lx + rx)} ${shown(ly)}Z`
                    : `M${shown(lx + rx)} ${shown(ly)}A${shown(rx)} ${shown(ry)} 0 0 0 ${shown(lx)} ${shown(ly + ry)}L${
                      shown(lx)
                    } ${shown(ly + lh - ry)}A${shown(rx)} ${shown(ry)} 0 0 0 ${shown(lx + rx)} ${shown(ly + lh)}L${
                      shown(lx + lw - rx)
                    } ${shown(ly + lh)}A${shown(rx)} ${shown(ry)} 0 0 0 ${shown(lx + lw)} ${shown(ly + lh - ry)}L${
                      shown(lx + lw)
                    } ${shown(ly + ry)}A${shown(rx)} ${shown(ry)} 0 0 0 ${shown(lx + lw - rx)} ${shown(ly)}L${
                      shown(lx + rx)
                    } ${shown(ly)}Z`
                )
              } else {
                pathParts.push(
                  devCw
                    ? `M${shown(lx)} ${shown(ly)}L${shown(lx + lw)} ${shown(ly)}L${shown(lx + lw)} ${shown(ly + lh)}L${
                      shown(lx)
                    } ${shown(ly + lh)}Z`
                    : `M${shown(lx)} ${shown(ly)}L${shown(lx)} ${shown(ly + lh)}L${shown(lx + lw)} ${shown(ly + lh)}L${
                      shown(lx + lw)
                    } ${shown(ly)}Z`
                )
              }
            }
          } else if (rtype === 42) {
            const halfSw = strokeWidthOf(state, minStroke) / 2
            emit(
              `<ellipse cx="${shown(lx + lw / 2)}" cy="${shown(ly + lh / 2)}" rx="${shown(lw / 2)}" ry="${
                shown(lh / 2)
              }"${fillAttrs(state)}${strokeAttrs(state, minStroke)}/>`,
              { x1: lx - halfSw, y1: ly - halfSw, x2: lx + lw + halfSw, y2: ly + lh + halfSw }
            )
          } else {
            const sxAxis = Math.abs(state.m11 * (state.vex / (state.wex || 1)))
            const syAxis = Math.abs(state.m22 * (state.vey / (state.wey || 1)))
            const rx = rtype === 44 && rsize >= 32
              ? Math.min(lw / 2, Math.abs(view.getInt32(off + 24, true)) * sxAxis / 2)
              : 0
            const ry = rtype === 44 && rsize >= 32
              ? Math.min(lh / 2, Math.abs(view.getInt32(off + 28, true)) * syAxis / 2)
              : 0
            const round = rx > 0 || ry > 0 ? ` rx="${shown(rx)}" ry="${shown(ry)}"` : ""
            const sw = strokeWidthOf(state, minStroke)
            const backdrop = rx === 0 && ry === 0
              ? rectBackdropEntries(lx, ly, lw, lh, sw, state, "", emfClipKey())
              : { x1: lx - sw / 2, y1: ly - sw / 2, x2: lx + lw + sw / 2, y2: ly + lh + sw / 2 }
            emit(
              `<rect x="${shown(lx)}" y="${shown(ly)}" width="${shown(lw)}" height="${shown(lh)}"${round}${
                fillAttrs(state)
              }${strokeAttrs(state, minStroke)}/>`,
              backdrop
            )
          }
        }
        break
      case 57: // EMR_SETARCDIRECTION
        if (rsize >= 12) state.arcDirection = view.getUint32(off + 8, true)
        break
      case 58: // EMR_SETMITERLIMIT
        if (rsize >= 12) {
          const rawU32 = view.getUint32(off + 8, true)
          const rawF32 = view.getFloat32(off + 8, true)
          const ml = rawU32 > 0 && rawU32 < 0x3f800000 ? rawU32 : rawF32
          if (Number.isFinite(ml) && ml >= 1) state.miterLimit = ml
        }
        break
      case 41: // EMR_ANGLEARC
        if (rsize >= 28) {
          const acx = view.getInt32(off + 8, true)
          const acy = view.getInt32(off + 12, true)
          const radius = view.getUint32(off + 16, true)
          const startDeg = view.getFloat32(off + 20, true)
          const sweepDeg = view.getFloat32(off + 24, true)
          if (Number.isFinite(startDeg) && Number.isFinite(sweepDeg)) {
            const a1 = -(startDeg % 360) * Math.PI / 180
            const absSweep = Math.abs(sweepDeg)
            const remDeg = absSweep >= 360 ? sweepDeg % 360 : sweepDeg
            const remDelta = -remDeg * Math.PI / 180
            const startLogX = acx + radius * Math.cos(a1)
            const startLogY = acy + radius * Math.sin(a1)
            const endLogX = acx + radius * Math.cos(a1 + remDelta)
            const endLogY = acy + radius * Math.sin(a1 + remDelta)
            const [cpx, cpy] = mapPt(state, state.cx, state.cy)
            const [spx, spy] = mapPt(state, startLogX, startLogY)
            const parts: Array<string> = [
              inPath && pathAtCp
                ? `L${shown(spx)} ${shown(spy)}`
                : `M${shown(cpx)} ${shown(cpy)}L${shown(spx)} ${shown(spy)}`
            ]
            const buildArcSegs = (startRad: number, deltaRad: number, target: Array<string>) => {
              if (deltaRad === 0) return
              const segs = Math.max(1, Math.ceil(Math.abs(deltaRad) / (Math.PI / 2)))
              const step = deltaRad / segs
              const k = (4 / 3) * Math.tan(step / 4)
              for (let i = 0; i < segs; i++) {
                const t0 = startRad + i * step
                const t1 = i === segs - 1 ? startRad + deltaRad : t0 + step
                const cos0 = Math.cos(t0)
                const sin0 = Math.sin(t0)
                const cos1 = Math.cos(t1)
                const sin1 = Math.sin(t1)
                const [c1x, c1y] = mapPt(state, acx + radius * (cos0 - k * sin0), acy + radius * (sin0 + k * cos0))
                const [c2x, c2y] = mapPt(state, acx + radius * (cos1 + k * sin1), acy + radius * (sin1 - k * cos1))
                const [ex, ey] = mapPt(state, acx + radius * cos1, acy + radius * sin1)
                target.push(`C${shown(c1x)} ${shown(c1y)} ${shown(c2x)} ${shown(c2y)} ${shown(ex)} ${shown(ey)}`)
              }
            }
            const fullTurnsNum = Math.trunc(absSweep / 360)
            if (
              fullTurnsNum <= 512 &&
              (!inPath || fullTurnsNum <= 4 || pathDirectLoopCount + fullTurnsNum <= 16384)
            ) {
              for (let t = 0; t < fullTurnsNum; t++) {
                buildArcSegs(a1, (sweepDeg > 0 ? -2 : 2) * Math.PI, parts)
              }
              if (inPath && fullTurnsNum > 0) {
                pathDirectLoopCount += fullTurnsNum
                const [scx, scy] = mapPt(state, acx, acy)
                const [srx, sry] = mapPt(state, acx + radius, acy)
                const [sux, suy] = mapPt(state, acx, acy + radius)
                const key = `${shown(scx)},${shown(scy)},${shown(srx)},${shown(sry)},${shown(sux)},${shown(suy)}`
                const signedTurns = sweepDeg > 0 ? BigInt(fullTurnsNum) : -BigInt(fullTurnsNum)
                const existing = pathDirectTurns.get(key)
                if (existing !== undefined) {
                  existing.turns += signedTurns
                } else {
                  const ux = srx - scx
                  const uy = sry - scy
                  const vx = sux - scx
                  const vy = suy - scy
                  const det = ux * vy - uy * vx
                  pathDirectTurns.set(key, {
                    centerKey: `${shown(scx)},${shown(scy)}`,
                    cx: scx,
                    cy: scy,
                    ux,
                    uy,
                    vx,
                    vy,
                    area: Math.abs(det),
                    orient: det < 0 ? -1n : 1n,
                    turns: signedTurns
                  })
                }
              }
              buildArcSegs(a1, remDelta, parts)
            } else if (inPath) {
              const fullTurns = BigInt(Math.trunc(absSweep)) / 360n
              const signedTurns = sweepDeg > 0 ? fullTurns : -fullTurns
              const [scx, scy] = mapPt(state, acx, acy)
              const [srx, sry] = mapPt(state, acx + radius, acy)
              const [sux, suy] = mapPt(state, acx, acy + radius)
              const key = `${shown(scx)},${shown(scy)},${shown(srx)},${shown(sry)},${shown(sux)},${shown(suy)}`
              const existing = pathArcTurns.get(key)
              if (existing !== undefined) {
                existing.turns += signedTurns
              } else {
                const ccwParts: Array<string> = [`M${shown(srx)} ${shown(sry)}`]
                buildArcSegs(0, -2 * Math.PI, ccwParts)
                ccwParts.push("Z")
                const cwParts: Array<string> = [`M${shown(srx)} ${shown(sry)}`]
                buildArcSegs(0, 2 * Math.PI, cwParts)
                cwParts.push("Z")
                const ux = srx - scx
                const uy = sry - scy
                const vx = sux - scx
                const vy = suy - scy
                const det = ux * vy - uy * vx
                pathArcTurns.set(key, {
                  ccwLoop: Arr.join(ccwParts, ""),
                  cwLoop: Arr.join(cwParts, ""),
                  centerKey: `${shown(scx)},${shown(scy)}`,
                  cx: scx,
                  cy: scy,
                  ux,
                  uy,
                  vx,
                  vy,
                  area: Math.abs(det),
                  orient: det < 0 ? -1n : 1n,
                  turns: signedTurns
                })
              }
              buildArcSegs(a1, remDelta, parts)
            } else {
              buildArcSegs(a1, (sweepDeg > 0 ? -2 : 2) * Math.PI, parts)
              buildArcSegs(a1, remDelta, parts)
            }
            const d = Arr.join(parts, "")
            const prevCx = state.cx
            const prevCy = state.cy
            state.cx = endLogX
            state.cy = endLogY
            if (inPath) {
              pathParts.push(d)
              if (prevCx !== startLogX || prevCy !== startLogY) {
                if (pathConnX0 === undefined) {
                  pathConnX0 = cpx
                  pathConnY0 = cpy
                }
                const vx = spx - pathConnX0
                const vy = spy - pathConnY0!
                if (pathConnDx === 0 && pathConnDy === 0) {
                  pathConnDx = vx
                  pathConnDy = vy
                } else if (Math.abs(vx * pathConnDy - vy * pathConnDx) > 1e-3) {
                  pathConnCollinear = false
                }
              }
              if (remDelta === 0 && pathConnCollinear) {
                pathArcPartsCount++
                pathArcPartIndices.add(pathParts.length - 1)
              }
              pathAtCp = true
            } else {
              emit(`<path fill="none"${strokeAttrs(state, minStroke)} d="${d}"/>`)
            }
          }
        }
        break
      case 45: // EMR_ARC
      case 46: // EMR_CHORD
      case 47: // EMR_PIE
      case 55: // EMR_ARCTO
        if (rsize >= 40) {
          const rawL = view.getInt32(off + 8, true)
          const rawT = view.getInt32(off + 12, true)
          const rawR = view.getInt32(off + 16, true)
          const rawB = view.getInt32(off + 20, true)
          const rawSx = view.getInt32(off + 24, true)
          const rawSy = view.getInt32(off + 28, true)
          const rawEx = view.getInt32(off + 32, true)
          const rawEy = view.getInt32(off + 36, true)
          const isArcTo = rtype === 55
          const mode = rtype === 47 ? "pie" : rtype === 46 ? "chord" : "arc"
          const clockwise = state.arcDirection === 2
          const logCx = (rawL + rawR) / 2
          const logCy = (rawT + rawB) / 2
          const logRx = Math.abs(rawR - rawL) / 2
          const logRy = Math.abs(rawB - rawT) / 2
          const logA1 = Math.atan2((rawSy - logCy) / Math.max(logRy, 1e-6), (rawSx - logCx) / Math.max(logRx, 1e-6))
          const logA2 = Math.atan2((rawEy - logCy) / Math.max(logRy, 1e-6), (rawEx - logCx) / Math.max(logRx, 1e-6))
          const startLogX = logCx + logRx * Math.cos(logA1)
          const startLogY = logCy + logRy * Math.sin(logA1)
          const endLogX = logCx + logRx * Math.cos(logA2)
          const endLogY = logCy + logRy * Math.sin(logA2)
          let d: string
          if (state.m12 !== 0 || state.m21 !== 0) {
            let delta = clockwise ? logA2 - logA1 : logA1 - logA2
            while (delta <= 0) delta += Math.PI * 2
            const segs = Math.max(1, Math.ceil(delta / (Math.PI / 2)))
            const dir = clockwise ? 1 : -1
            const step = dir * delta / segs
            const k = (4 / 3) * Math.tan(Math.abs(step) / 4)
            const [s0, s1] = mapPt(state, startLogX, startLogY)
            const parts: Array<string> = mode === "pie"
              ? (() => {
                const [mcx, mcy] = mapPt(state, logCx, logCy)
                return [`M${shown(mcx)} ${shown(mcy)}L${shown(s0)} ${shown(s1)}`]
              })()
              : isArcTo
              ? (() => {
                const [cpx, cpy] = mapPt(state, state.cx, state.cy)
                return inPath && pathAtCp
                  ? [`L${shown(s0)} ${shown(s1)}`]
                  : [`M${shown(cpx)} ${shown(cpy)}L${shown(s0)} ${shown(s1)}`]
              })()
              : [`M${shown(s0)} ${shown(s1)}`]
            for (let i = 0; i < segs; i++) {
              const t0 = logA1 + i * step
              const t1 = t0 + step
              const cos0 = Math.cos(t0)
              const sin0 = Math.sin(t0)
              const cos1 = Math.cos(t1)
              const sin1 = Math.sin(t1)
              const [c1x, c1y] = mapPt(
                state,
                logCx + logRx * (cos0 - dir * k * sin0),
                logCy + logRy * (sin0 + dir * k * cos0)
              )
              const [c2x, c2y] = mapPt(
                state,
                logCx + logRx * (cos1 + dir * k * sin1),
                logCy + logRy * (sin1 - dir * k * cos1)
              )
              const [ex, ey] = mapPt(state, logCx + logRx * cos1, logCy + logRy * sin1)
              parts.push(`C${shown(c1x)} ${shown(c1y)} ${shown(c2x)} ${shown(c2y)} ${shown(ex)} ${shown(ey)}`)
            }
            if (mode !== "arc") parts.push("Z")
            d = Arr.join(parts, "")
          } else {
            const [x1, y1] = mapPt(state, rawL, rawT)
            const [x2, y2] = mapPt(state, rawR, rawB)
            const [sx, sy] = mapPt(state, rawSx, rawSy)
            const [ex, ey] = mapPt(state, rawEx, rawEy)
            const det = (state.m11 * state.m22 - state.m12 * state.m21) *
              (state.vex / (state.wex || 1)) * (state.vey / (state.wey || 1))
            const arc = arcPathD(
              (x1 + x2) / 2,
              (y1 + y2) / 2,
              Math.abs(x2 - x1) / 2,
              Math.abs(y2 - y1) / 2,
              sx,
              sy,
              ex,
              ey,
              mode,
              det < 0 ? !clockwise : clockwise
            )
            if (isArcTo) {
              const [cpx, cpy] = mapPt(state, state.cx, state.cy)
              const bodyArc = Str.replace(/^M/, "L")(arc)
              d = inPath && pathAtCp ? bodyArc : `M${shown(cpx)} ${shown(cpy)}${bodyArc}`
            } else {
              d = arc
            }
          }
          if (isArcTo) {
            state.cx = endLogX
            state.cy = endLogY
          }
          if (inPath) {
            pathParts.push(d)
            pathAtCp = isArcTo
          } else {
            emit(
              `<path${mode === "arc" ? ` fill="none"` : fillAttrs(state)}${strokeAttrs(state, minStroke)} d="${d}"/>`
            )
          }
        }
        break
      case 2: // POLYBEZIER
      case 3: // POLYGON
      case 4: // POLYLINE
      case 5: // POLYBEZIERTO
      case 6: // POLYLINETO
      case 85: // POLYBEZIER16
      case 86: // POLYGON16
      case 87: // POLYLINE16
      case 88: // POLYBEZIERTO16
      case 89: // POLYLINETO16
        if (rsize >= 28) {
          const is16 = rtype >= 85
          const count = view.getUint32(off + 24, true)
          const pts = readPts(off + 28, count, is16, end)
          const isBez = rtype === 2 || rtype === 5 || rtype === 85 || rtype === 88
          const isTo = rtype === 5 || rtype === 6 || rtype === 88 || rtype === 89
          const isPoly = rtype === 3 || rtype === 86
          if (pts.length > 0) {
            const hasOpenSubpath = inPath && pathAtCp
            const d = isBez
              ? bezierD(pts, isTo, hasOpenSubpath)
              : isTo
              ? (() => {
                const prefix = hasOpenSubpath
                  ? ""
                  : (() => {
                    const [sx, sy] = mapPt(state, state.cx, state.cy)
                    return `M${shown(sx)} ${shown(sy)}`
                  })()
                return `${prefix}${Arr.join(Arr.map(pts, ([px, py]) => `L${shown(px)} ${shown(py)}`), "")}`
              })()
              : polyD(pts, isPoly)
            if (isTo && count > 0) {
              const lastOff = off + 28 + (count - 1) * (is16 ? 4 : 8)
              if (lastOff + (is16 ? 4 : 8) <= end) {
                state.cx = is16 ? view.getInt16(lastOff, true) : view.getInt32(lastOff, true)
                state.cy = is16 ? view.getInt16(lastOff + 2, true) : view.getInt32(lastOff + 4, true)
              }
            }
            if (inPath) {
              pathParts.push(d)
              pathAtCp = isTo
            } else {
              emit(`<path${isPoly ? fillAttrs(state) : ` fill="none"`}${strokeAttrs(state, minStroke)} d="${d}"/>`)
            }
          }
        }
        break
      case 7: // POLYPOLYLINE
      case 8: // POLYPOLYGON
      case 90: // POLYPOLYLINE16
      case 91: // POLYPOLYGON16
        if (rsize >= 32) {
          const is16 = rtype >= 90
          const isPoly = rtype === 8 || rtype === 91
          const numPolys = view.getUint32(off + 24, true)
          const countsOff = off + 32
          const ptsOff = countsOff + numPolys * 4
          if (ptsOff <= end) {
            const segs: Array<string> = []
            let cursor = ptsOff
            for (let p = 0; p < numPolys; p++) {
              const cnt = view.getUint32(countsOff + p * 4, true)
              const pts = readPts(cursor, cnt, is16, end)
              cursor += cnt * (is16 ? 4 : 8)
              if (pts.length > 0) segs.push(polyD(pts, isPoly))
            }
            const d = Arr.join(segs, "")
            if (d !== "") {
              if (inPath) {
                pathParts.push(d)
                pathAtCp = false
              } else {
                emit(`<path${isPoly ? fillAttrs(state) : ` fill="none"`}${strokeAttrs(state, minStroke)} d="${d}"/>`)
              }
            }
          }
        }
        break
      case 59: // EMR_BEGINPATH
        inPath = true
        pathAtCp = false
        pathParts = []
        pathArcTurns.clear()
        pathDirectTurns.clear()
        pathDirectLoopCount = 0
        pathArcPartsCount = 0
        pathArcPartIndices.clear()
        pathConnX0 = undefined
        pathConnY0 = undefined
        pathConnDx = 0
        pathConnDy = 0
        pathConnCollinear = true
        break
      case 60: // EMR_ENDPATH
        if (inPath && pathArcTurns.size > 0) {
          const gcdBig = (a: bigint, b: bigint): bigint => {
            let x = a < 0n ? -a : a
            let y = b < 0n ? -b : b
            while (y !== 0n) {
              const r = x % y
              x = y
              y = r
            }
            return x
          }
          const totals = new Map<string, bigint>()
          for (const [key, entry] of pathArcTurns.entries()) {
            totals.set(key, entry.turns + (pathDirectTurns.get(key)?.turns ?? 0n))
          }
          // Exact O(N) concentric reduction: when all ellipses share the same center and are strictly
          // nested (verified via 2x2 spectral norm ||M_outer^{-1} M_inner||_2 <= 1, handling shear/rotation),
          // cumulative annulus winding S_j maps to T_j in {0, 1, 2}, preserving BOTH WINDING and ALTERNATE.
          const ellipseContains = (
            outer: { readonly ux: number; readonly uy: number; readonly vx: number; readonly vy: number },
            inner: { readonly ux: number; readonly uy: number; readonly vx: number; readonly vy: number }
          ): boolean => {
            const detO = outer.ux * outer.vy - outer.uy * outer.vx
            if (Math.abs(detO) < 1e-12) return false
            // M = outer^{-1} * inner
            const a = (outer.vy * inner.ux - outer.vx * inner.uy) / detO
            const b = (outer.vy * inner.vx - outer.vx * inner.vy) / detO
            const c = (-outer.uy * inner.ux + outer.ux * inner.uy) / detO
            const d = (-outer.uy * inner.vx + outer.ux * inner.vy) / detO
            const frob2 = a * a + b * b + c * c + d * d
            const detM = a * d - b * c
            const disc = Math.max(0, frob2 * frob2 - 4 * detM * detM)
            const sigmaMax2 = 0.5 * (frob2 + Math.sqrt(disc))
            return sigmaMax2 <= 1 + 1e-6
          }
          let concentricHandled = false
          if (pathParts.length === pathArcPartsCount) {
            type ConcentricItem = {
              readonly key: string
              readonly centerKey: string
              readonly ux: number
              readonly uy: number
              readonly vx: number
              readonly vy: number
              readonly area: number
              readonly orient: bigint
              readonly directTurns: bigint
              readonly deferred?: { readonly ccwLoop: string; readonly cwLoop: string } | undefined
              readonly totalTurns: bigint
            }
            const items: Array<ConcentricItem> = []
            for (const [key, entry] of pathArcTurns.entries()) {
              const directTurns = pathDirectTurns.get(key)?.turns ?? 0n
              items.push({
                key,
                centerKey: entry.centerKey,
                ux: entry.ux,
                uy: entry.uy,
                vx: entry.vx,
                vy: entry.vy,
                area: entry.area,
                orient: entry.orient,
                directTurns,
                deferred: { ccwLoop: entry.ccwLoop, cwLoop: entry.cwLoop },
                totalTurns: entry.turns + directTurns
              })
            }
            for (const [key, entry] of pathDirectTurns.entries()) {
              if (pathArcTurns.has(key)) continue
              items.push({
                key,
                centerKey: entry.centerKey,
                ux: entry.ux,
                uy: entry.uy,
                vx: entry.vx,
                vy: entry.vy,
                area: entry.area,
                orient: entry.orient,
                directTurns: entry.turns,
                deferred: undefined,
                totalTurns: entry.turns
              })
            }
            const firstCenter = items[0]?.centerKey
            let allSameCenter = firstCenter !== undefined
            if (allSameCenter) {
              for (const it of items) {
                if (it.centerKey !== firstCenter) {
                  allSameCenter = false
                  break
                }
              }
            }
            if (allSameCenter) {
              items.sort((a, b) => b.area - a.area)
              let strictlyNested = true
              for (let idx = 1; idx < items.length; idx++) {
                if (!ellipseContains(items[idx - 1]!, items[idx]!)) {
                  strictlyNested = false
                  break
                }
              }
              if (strictlyNested) {
                const cumS: Array<bigint> = []
                let runS = 0n
                for (const item of items) {
                  runS += item.totalTurns * item.orient
                  cumS.push(runS)
                }
                let prevActualT = 0n
                for (let idx = 0; idx < items.length; idx++) {
                  const item = items[idx]!
                  if (item.deferred === undefined) {
                    prevActualT += item.directTurns * item.orient
                    continue
                  }
                  // Inspect any immediately following direct-only circles before the next deferred circle.
                  let targetT: bigint | undefined
                  let cumD = 0n
                  const forbidden = new Set<bigint>()
                  for (let k = idx + 1; k < items.length && items[k]!.deferred === undefined; k++) {
                    cumD += items[k]!.directTurns * items[k]!.orient
                    if (cumS[k]! === 0n) {
                      targetT = -cumD
                      break
                    }
                    forbidden.add(-cumD)
                  }
                  if (targetT === undefined) {
                    const curS = cumS[idx]!
                    if (curS === 0n) {
                      targetT = 0n
                    } else {
                      let cand = curS % 2n !== 0n ? 1n : 2n
                      while (forbidden.has(cand)) cand += 2n
                      targetT = cand
                    }
                  }
                  const delta = targetT - (prevActualT + item.directTurns * item.orient)
                  prevActualT = targetT
                  if (delta === 0n) {
                    if (item.directTurns === 0n) pathParts.push(item.deferred.ccwLoop, item.deferred.cwLoop)
                  } else {
                    const count = delta < 0n ? Number(-delta) : Number(delta)
                    const loop = delta * item.orient > 0n ? item.deferred.ccwLoop : item.deferred.cwLoop
                    for (let t = 0; t < count; t++) pathParts.push(loop)
                  }
                }
                concentricHandled = true
              }
            }
          }
          if (!concentricHandled) {
            const emitArcComponent = (
              compArc: typeof pathArcTurns,
              compDirect: typeof pathDirectTurns,
              maxTotalLoops: bigint,
              compNonArcCount: bigint
            ): void => {
              const pureArcs = compNonArcCount === 0n
              const compTotals = new Map<string, bigint>()
              for (const [key, entry] of compArc.entries()) {
                compTotals.set(key, entry.turns + (compDirect.get(key)?.turns ?? 0n))
              }
              if (pureArcs && compArc.size === 1 && compDirect.size === 0) {
                for (const [key, entry] of compArc.entries()) {
                  const t = compTotals.get(key)!
                  if (t === 0n) {
                    pathParts.push(entry.ccwLoop, entry.cwLoop)
                  } else {
                    const loops = t % 2n === 0n ? 2 : 1
                    const loop = t > 0n ? entry.ccwLoop : entry.cwLoop
                    for (let i = 0; i < loops; i++) pathParts.push(loop)
                  }
                }
                return
              }
              // When all full-turn windings in this component are in compArc (no direct turns or non-arc shapes),
              // dividing by an odd GCD (or even GCD/2) preserves all linear combinations AND even-odd parity.
              let gcdDiv = 1n
              if (compDirect.size === 0 && pureArcs) {
                let g = 0n
                for (const t of compTotals.values()) {
                  if (t !== 0n) g = g === 0n ? (t < 0n ? -t : t) : gcdBig(g, t)
                }
                if (g > 1n) gcdDiv = g % 2n === 0n ? (g > 2n ? g / 2n : 1n) : g
              }
              const entryCount = BigInt(Math.max(1, compArc.size))
              const maxPerEntry = maxTotalLoops / entryCount > 2n ? maxTotalLoops / entryCount : 2n
              let totalAbsSum = 0n
              let maxOverNeeded = 0n
              let minOverAbs = -1n
              let overPosCount = 0
              let overNegCount = 0
              let allPosCount = 0
              let allNegCount = 0
              let nonOverSum = 0n
              for (const [key, t] of compTotals.entries()) {
                const orient = compArc.get(key)!.orient
                const direct = compDirect.get(key)?.turns ?? 0n
                const st = (t / gcdDiv) * orient
                const neededRaw = t / gcdDiv - direct
                const neededAbs = neededRaw < 0n ? -neededRaw : neededRaw
                const a = st < 0n ? -st : st
                totalAbsSum += neededAbs === 0n && direct === 0n ? 2n : neededAbs
                if (st > 0n) allPosCount++
                else if (st < 0n) allNegCount++
                if (neededAbs > maxPerEntry) {
                  if (neededAbs > maxOverNeeded) maxOverNeeded = neededAbs
                  if (minOverAbs < 0n || a < minOverAbs) minOverAbs = a
                  if (st > 0n) overPosCount++
                  else if (st < 0n) overNegCount++
                } else {
                  nonOverSum += a
                }
              }
              let directOnlySum = 0n
              for (const [key, dEntry] of compDirect.entries()) {
                if (compTotals.has(key) || dEntry.turns === 0n) continue
                directOnlySum += dEntry.turns < 0n ? -dEntry.turns : dEntry.turns
              }
              nonOverSum += directOnlySum
              // Only clamp/shift when the SUM of required deferred loops actually exceeds maxTotalLoops.
              const hasOverflow = totalAbsSum > maxTotalLoops
              const exactTargets = new Map<string, bigint>()
              let exactSolved = false
              if (hasOverflow && compArc.size <= 14 && compNonArcCount <= 64n) {
                // Exact rational RREF solver over pairwise-overlapping cliques in device-space winding
                // (turns * orient): finds a scaled integer vector x_i (same signs & parities,
                // sum |x_i - direct_i| <= maxTotalLoops) that preserves EVERY clique with
                // |tSum| <= compNonArcCount exactly (A x = b) and keeps every other clique strictly
                // outside [-compNonArcCount, +compNonArcCount].
                const varKeys: Array<string> = []
                const varTotals: Array<bigint> = []
                const varDirects: Array<bigint> = []
                const varOrients: Array<bigint> = []
                const nodeBoxes: Array<{ minX: number; maxX: number; minY: number; maxY: number }> = []
                const pushBox = (e: {
                  readonly cx: number
                  readonly cy: number
                  readonly ux: number
                  readonly uy: number
                  readonly vx: number
                  readonly vy: number
                }): void => {
                  const hw = Math.hypot(e.ux, e.vx)
                  const hh = Math.hypot(e.uy, e.vy)
                  nodeBoxes.push({ minX: e.cx - hw, maxX: e.cx + hw, minY: e.cy - hh, maxY: e.cy + hh })
                }
                for (const [key, e] of compArc.entries()) {
                  varKeys.push(key)
                  varOrients.push(e.orient)
                  varTotals.push((compTotals.get(key)! / gcdDiv) * e.orient)
                  varDirects.push((compDirect.get(key)?.turns ?? 0n) * e.orient)
                  pushBox(e)
                }
                const fixedTurns: Array<bigint> = []
                for (const [key, de] of compDirect.entries()) {
                  if (compArc.has(key) || de.turns === 0n) continue
                  fixedTurns.push(de.turns * de.orient)
                  pushBox(de)
                }
                const nVars = varKeys.length
                const nAll = nVars + fixedTurns.length
                if (nAll <= 16) {
                  const adjMask: Array<number> = Arr.makeBy(nAll, () => 0)
                  for (let i = 0; i < nAll; i++) {
                    const a = nodeBoxes[i]!
                    for (let j = i + 1; j < nAll; j++) {
                      const b = nodeBoxes[j]!
                      const overlaps = !pureArcs || (
                        a.maxX >= b.minX - 1e-6 && b.maxX >= a.minX - 1e-6 &&
                        a.maxY >= b.minY - 1e-6 && b.maxY >= a.minY - 1e-6
                      )
                      if (overlaps) {
                        adjMask[i] = adjMask[i]! | (1 << j)
                        adjMask[j] = adjMask[j]! | (1 << i)
                      }
                    }
                  }
                  const zeroRows: Array<{ readonly varMask: number; readonly rhs: bigint }> = []
                  const nonZeroChecks: Array<{ readonly varMask: number; readonly fixedSum: bigint }> = []
                  let cliqueVisits = 0
                  const enumCliques = (
                    start: number,
                    candMask: number,
                    vMask: number,
                    fSum: bigint,
                    tSum: bigint
                  ): void => {
                    if (++cliqueVisits > 40000) return
                    if (vMask !== 0) {
                      const absSumT = tSum < 0n ? -tSum : tSum
                      if (absSumT <= compNonArcCount) {
                        zeroRows.push({ varMask: vMask, rhs: tSum - fSum })
                      } else {
                        nonZeroChecks.push({ varMask: vMask, fixedSum: fSum })
                      }
                    }
                    for (let i = start; i < nAll; i++) {
                      if ((candMask & (1 << i)) === 0) continue
                      const nextCand = candMask & adjMask[i]!
                      if (i < nVars) {
                        enumCliques(i + 1, nextCand, vMask | (1 << i), fSum, tSum + varTotals[i]!)
                      } else {
                        const ft = fixedTurns[i - nVars]!
                        enumCliques(i + 1, nextCand, vMask, fSum + ft, tSum + ft)
                      }
                    }
                  }
                  enumCliques(0, (1 << nAll) - 1, 0, 0n, 0n)
                  if (cliqueVisits <= 40000) {
                    // Exact rational RREF on zeroRows: sum_{i in varMask} x_i = -fixedSum
                    type Q = readonly [bigint, bigint]
                    const qNorm = (n: bigint, d: bigint): Q => {
                      if (n === 0n) return [0n, 1n]
                      const nn = d < 0n ? -n : n
                      const dd = d < 0n ? -d : d
                      const g = gcdBig(nn, dd)
                      return [nn / g, dd / g]
                    }
                    const qSub = (a: Q, b: Q): Q => qNorm(a[0] * b[1] - b[0] * a[1], a[1] * b[1])
                    const qMul = (a: Q, b: Q): Q => qNorm(a[0] * b[0], a[1] * b[1])
                    const qDiv = (a: Q, b: Q): Q => qNorm(a[0] * b[1], a[1] * b[0])
                    const mat: Array<Array<Q>> = []
                    for (const zr of zeroRows) {
                      const row: Array<Q> = []
                      for (let c = 0; c < nVars; c++) row.push((zr.varMask & (1 << c)) !== 0 ? [1n, 1n] : [0n, 1n])
                      row.push([zr.rhs, 1n])
                      mat.push(row)
                    }
                    const pivotCols: Array<number> = []
                    let rCur = 0
                    for (let col = 0; col < nVars && rCur < mat.length; col++) {
                      let piv = -1
                      for (let r = rCur; r < mat.length; r++) {
                        if (mat[r]![col]![0] !== 0n) {
                          piv = r
                          break
                        }
                      }
                      if (piv === -1) continue
                      const tmp = mat[rCur]!
                      mat[rCur] = mat[piv]!
                      mat[piv] = tmp
                      const pVal = mat[rCur]![col]!
                      for (let c = col; c <= nVars; c++) mat[rCur]![c] = qDiv(mat[rCur]![c]!, pVal)
                      for (let r = 0; r < mat.length; r++) {
                        if (r === rCur) continue
                        const f = mat[r]![col]!
                        if (f[0] === 0n) continue
                        for (let c = col; c <= nVars; c++) {
                          mat[r]![c] = qSub(mat[r]![c]!, qMul(f, mat[rCur]![c]!))
                        }
                      }
                      pivotCols.push(col)
                      rCur++
                    }
                    const pivotSet = new Set(pivotCols)
                    const freeCols: Array<number> = []
                    for (let c = 0; c < nVars; c++) {
                      if (!pivotSet.has(c)) freeCols.push(c)
                    }
                    let commonDen = 1n
                    for (let r = 0; r < pivotCols.length; r++) {
                      for (const fc of freeCols) {
                        const d = mat[r]![fc]![1]
                        commonDen = (commonDen / gcdBig(commonDen, d)) * d
                        if (commonDen > 1024n) break
                      }
                      if (commonDen > 1024n) break
                    }
                    if (freeCols.length > 0 && commonDen <= 1024n) {
                      const stepUnit = 2n * commonDen
                      const evalCand = (freeVals: ReadonlyArray<bigint>): Array<bigint> | undefined => {
                        const x: Array<bigint> = Arr.makeBy(nVars, () => 0n)
                        for (let fi = 0; fi < freeCols.length; fi++) x[freeCols[fi]!] = freeVals[fi]!
                        for (let r = 0; r < pivotCols.length; r++) {
                          const pc = pivotCols[r]!
                          let deltaNum = 0n
                          for (let fi = 0; fi < freeCols.length; fi++) {
                            const fc = freeCols[fi]!
                            const m = mat[r]![fc]!
                            if (m[0] === 0n) continue
                            const df = x[fc]! - varTotals[fc]!
                            deltaNum += (m[0] * (commonDen / m[1])) * df
                          }
                          if (deltaNum % commonDen !== 0n) return undefined
                          x[pc] = varTotals[pc]! - deltaNum / commonDen
                        }
                        let loopSum = 0n
                        for (let i = 0; i < nVars; i++) {
                          const orig = varTotals[i]!
                          const xi = x[i]!
                          if (orig > 0n && xi <= 0n) return undefined
                          if (orig < 0n && xi >= 0n) return undefined
                          if (orig === 0n && xi !== 0n) return undefined
                          const need = xi - varDirects[i]!
                          const absN = need < 0n ? -need : need
                          loopSum += absN === 0n && varDirects[i]! === 0n ? 2n : absN
                        }
                        if (loopSum > maxTotalLoops) return undefined
                        return x
                      }
                      const countCollisions = (x: ReadonlyArray<bigint>): number => {
                        let cnt = 0
                        for (const chk of nonZeroChecks) {
                          let s = chk.fixedSum
                          for (let i = 0; i < nVars; i++) {
                            if ((chk.varMask & (1 << i)) !== 0) s += x[i]!
                          }
                          const absS = s < 0n ? -s : s
                          if (absS <= compNonArcCount) cnt++
                        }
                        return cnt
                      }
                      const scaleConfigs: ReadonlyArray<readonly [bigint, bigint]> = [
                        [85n, 256n],
                        [70n, 256n],
                        [50n, 256n],
                        [85n, 0n],
                        [70n, 0n],
                        [50n, 0n],
                        [30n, 0n],
                        [15n, 0n]
                      ]
                      for (const [numPct, keepThresh] of scaleConfigs) {
                        const curFree: Array<bigint> = []
                        for (const fc of freeCols) {
                          const orig = varTotals[fc]!
                          const absOrig = orig < 0n ? -orig : orig
                          if (keepThresh > 0n && absOrig <= keepThresh) {
                            curFree.push(orig)
                            continue
                          }
                          const target = (orig * maxTotalLoops * numPct) / (totalAbsSum * 100n)
                          const k = (orig - target) / stepUnit
                          let val = orig - k * stepUnit
                          if (orig > 0n && val <= 0n) {
                            const rem = ((orig % stepUnit) + stepUnit) % stepUnit
                            val = rem > 0n ? rem : stepUnit
                          } else if (orig < 0n && val >= 0n) {
                            const rem = ((orig % stepUnit) + stepUnit) % stepUnit
                            val = rem > 0n ? rem - stepUnit : -stepUnit
                          }
                          curFree.push(val)
                        }
                        let curSol = evalCand(curFree)
                        let curCols = curSol !== undefined ? countCollisions(curSol) : 1_000_000
                        if (curSol !== undefined && curCols === 0) {
                          for (let i = 0; i < nVars; i++) exactTargets.set(varKeys[i]!, curSol[i]! * varOrients[i]!)
                          exactSolved = true
                          break
                        }
                        // Iterative greedy descent: perturb free variables by small multiples of stepUnit
                        // so multiple simultaneous rounding collisions are cleared one by one.
                        for (let step = 0; step < 32 && curCols > 0; step++) {
                          let bestFree: Array<bigint> | undefined
                          let bestSol: Array<bigint> | undefined
                          let bestCols = curCols
                          for (let mult = 1n; mult <= 4n && bestCols > 0; mult++) {
                            for (let fi = 0; fi < freeCols.length && bestCols > 0; fi++) {
                              for (const dir of [1n, -1n]) {
                                const trial = [...curFree]
                                trial[fi] = trial[fi]! + dir * mult * stepUnit
                                const sol = evalCand(trial)
                                if (sol === undefined) continue
                                const cols = countCollisions(sol)
                                if (cols < bestCols) {
                                  bestCols = cols
                                  bestFree = trial
                                  bestSol = sol
                                  if (cols === 0) break
                                }
                              }
                            }
                          }
                          if (bestFree === undefined || bestSol === undefined) break
                          for (let fi = 0; fi < freeCols.length; fi++) curFree[fi] = bestFree[fi]!
                          curSol = bestSol
                          curCols = bestCols
                        }
                        if (curSol !== undefined && curCols === 0) {
                          for (let i = 0; i < nVars; i++) exactTargets.set(varKeys[i]!, curSol[i]! * varOrients[i]!)
                          exactSolved = true
                          break
                        }
                      }
                    }
                  }
                }
              }
              // Shifting a 1:k opposite-sign group by per-entry even shifts s_i (with the single
              // side shifted by sum(s_i)) preserves the exact full-intersection winding sum AND all parities
              // even for unequal magnitudes (e.g. +40001, -28000, -12001 -> +10921, -2, -10919).
              const isOneToMany = (overPosCount === 1 && allNegCount >= 1) || (overNegCount === 1 && allPosCount >= 1)
              const singleIsPos = overPosCount === 1 && allNegCount >= 1
              const shiftByKey = new Map<string, bigint>()
              let canUniformShift = false
              if (hasOverflow && !exactSolved && isOneToMany) {
                let singleKey = ""
                let singleNeeded = 0n
                let singleAbs = 0n
                let sameNonOver = 0n
                const oppEntries: Array<{ readonly key: string; readonly needed: bigint; readonly abs: bigint }> = []
                for (const [key, t] of compTotals.entries()) {
                  const orient = compArc.get(key)!.orient
                  const direct = compDirect.get(key)?.turns ?? 0n
                  const st = (t / gcdDiv) * orient
                  const neededRaw = t / gcdDiv - direct
                  const neededAbs = neededRaw < 0n ? -neededRaw : neededRaw
                  const a = st < 0n ? -st : st
                  const isSingle = singleIsPos ? st > 0n : st < 0n
                  if (isSingle) {
                    if (neededAbs > maxPerEntry) {
                      singleKey = key
                      singleNeeded = neededAbs
                      singleAbs = a
                    } else {
                      sameNonOver += a
                    }
                  } else if (st !== 0n) {
                    oppEntries.push({ key, needed: neededAbs, abs: a })
                  }
                }
                const sameFloor = sameNonOver + directOnlySum + 2n
                let effNonOver = sameNonOver + directOnlySum
                const manyList: Array<{ readonly key: string; readonly needed: bigint; readonly abs: bigint }> = []
                for (const item of oppEntries) {
                  if (item.needed > maxPerEntry || item.abs >= sameFloor) {
                    manyList.push(item)
                  } else {
                    effNonOver += item.abs
                  }
                }
                nonOverSum = effNonOver
                const floor = nonOverSum + 2n
                let pairMaxNeeded = singleNeeded
                for (const m of manyList) {
                  if (m.abs >= singleAbs && m.needed - (singleAbs - floor) <= maxPerEntry && m.needed > pairMaxNeeded) {
                    pairMaxNeeded = m.needed
                  }
                }
                // Compute required shift modulus (lcm of 2*k for any equal-magnitude group with k*abs === singleAbs)
                // so equal magnitudes in a cancelling subset receive identical even shifts (e.g. 40002 = 3*13334 -> mod 6).
                let shiftMod = 4n
                const absCounts = new Map<bigint, number>()
                for (const m of manyList) absCounts.set(m.abs, (absCounts.get(m.abs) ?? 0) + 1)
                for (const [mAbs, cnt] of absCounts.entries()) {
                  if (mAbs > 0n && singleAbs > mAbs && singleAbs % mAbs === 0n) {
                    const k = singleAbs / mAbs
                    if (k >= 2n && k <= BigInt(cnt)) {
                      const need = 2n * k
                      const lcm = (shiftMod / gcdBig(shiftMod, need)) * need
                      if (lcm <= 1024n) shiftMod = lcm
                    }
                  }
                }
                let pairShift = pairMaxNeeded > maxPerEntry
                  ? ((pairMaxNeeded - maxPerEntry + shiftMod - 1n) / shiftMod) * shiftMod
                  : 0n
                if (pairShift > 0n && singleAbs - pairShift < floor) {
                  pairShift = ((pairMaxNeeded - maxPerEntry + 1n) / 2n) * 2n
                }
                if (pairShift > 0n && singleAbs - pairShift >= floor) {
                  let pairTarget = singleAbs - pairShift
                  shiftByKey.set(singleKey, pairShift)
                  const restMany: Array<{ readonly key: string; readonly needed: bigint; readonly abs: bigint }> = []
                  for (const item of manyList) {
                    if (
                      item.abs === singleAbs ||
                      (item.abs - pairShift >= floor && item.needed - pairShift <= maxPerEntry)
                    ) {
                      shiftByKey.set(item.key, pairShift)
                    } else {
                      restMany.push(item)
                    }
                  }
                  const handledRestKeys = new Set<string>()
                  const handledSubsets: Array<
                    ReadonlyArray<
                      { readonly key: string; readonly abs: bigint; readonly minS: bigint; readonly maxS: bigint }
                    >
                  > = []
                  const shiftByAbs = new Map<bigint, bigint>()
                  const distributeShift = (
                    subset: ReadonlyArray<{ readonly key: string; readonly needed: bigint; readonly abs: bigint }>
                  ): boolean => {
                    let fixedShift = 0n
                    let rMinSum = 0n
                    let rMaxSum = 0n
                    const rBounds: Array<{ readonly key: string; readonly abs: bigint; minS: bigint; maxS: bigint }> =
                      []
                    for (const item of subset) {
                      if (handledRestKeys.has(item.key)) {
                        fixedShift += shiftByKey.get(item.key) ?? 0n
                        continue
                      }
                      const minS = item.needed > maxPerEntry ? ((item.needed - maxPerEntry + 1n) / 2n) * 2n : 0n
                      const maxRaw = item.abs - floor
                      const maxS = maxRaw >= 0n ? (maxRaw / 2n) * 2n : -1n
                      if (maxS < minS) return false
                      rMinSum += minS
                      rMaxSum += maxS
                      rBounds.push({ key: item.key, abs: item.abs, minS, maxS })
                    }
                    if (rBounds.length === 0) return false
                    const rAbsCounts = new Map<bigint, number>()
                    const rGroupIndices = new Map<bigint, Array<number>>()
                    for (let i = 0; i < rBounds.length; i++) {
                      const a = rBounds[i]!.abs
                      rAbsCounts.set(a, (rAbsCounts.get(a) ?? 0) + 1)
                      const list = rGroupIndices.get(a)
                      if (list !== undefined) list.push(i)
                      else rGroupIndices.set(a, [i])
                    }
                    const rGroups = Array.from(rGroupIndices.entries())
                    // If every magnitude group in this first cancelling subset shares a common multiplicity
                    // g > 1 (e.g. 3×8000 + 3×5334), bump pairShift to a multiple of 2*g so all equal
                    // magnitudes can receive identical even shifts.
                    if (fixedShift === 0n && handledSubsets.length === 0 && rGroups.length >= 1) {
                      let gCount = 0n
                      for (const [, idxs] of rGroups) {
                        const c = BigInt(idxs.length)
                        gCount = gCount === 0n ? c : gcdBig(gCount, c)
                      }
                      const rawNeed = 2n * gCount
                      const needMod = (shiftMod / gcdBig(shiftMod, rawNeed)) * rawNeed
                      if (gCount > 1n && needMod <= 1024n && pairShift % needMod !== 0n) {
                        const delta = needMod - (pairShift % needMod)
                        const nextPS = pairShift + delta
                        let canBump = singleAbs - nextPS >= floor && nextPS <= rMaxSum
                        if (canBump) {
                          for (const it of manyList) {
                            if (shiftByKey.get(it.key) === pairShift && it.abs - nextPS < floor) {
                              canBump = false
                              break
                            }
                          }
                        }
                        if (canBump) {
                          for (const it of manyList) {
                            if (shiftByKey.get(it.key) === pairShift) shiftByKey.set(it.key, nextPS)
                          }
                          pairShift = nextPS
                          pairTarget = singleAbs - pairShift
                          shiftByKey.set(singleKey, pairShift)
                        }
                      }
                    }
                    const remShift = pairShift - fixedShift
                    if (remShift < rMinSum || remShift > rMaxSum) return false
                    let absSum = 0n
                    for (const b of rBounds) absSum += b.abs
                    const remRes = absSum - remShift
                    // Distribute residuals proportionally to magnitude so distinct magnitudes stay
                    // distinct (preventing false winding cancellations) while equal magnitudes match.
                    const chosenShifts = Arr.map(rBounds, (b) => {
                      const targetRes = absSum > 0n ? (remRes * b.abs + absSum / 2n) / absSum : 0n
                      const rawShift = b.abs - targetRes
                      let evenShift = ((rawShift + 1n) / 2n) * 2n
                      if (evenShift < b.minS) evenShift = b.minS
                      if (evenShift > b.maxS) evenShift = b.maxS
                      return evenShift
                    })
                    let chosenSum = 0n
                    for (const s of chosenShifts) chosenSum += s
                    let diff = remShift - chosenSum
                    // First try group-preserving adjustments (adjusting all equal-magnitude members
                    // together, or pairs of groups) so duplicate magnitudes stay strictly synchronized.
                    for (let gStep = 0; gStep < 16 && diff !== 0n; gStep++) {
                      let moved = false
                      const sign: bigint = diff > 0n ? 1n : -1n
                      const absDiff = diff > 0n ? diff : -diff
                      // 1. Single group adjustment (e.g. unique group count=1, or count*2 <= absDiff)
                      let bestG = -1
                      let bestErr = 0n
                      for (let gi = 0; gi < rGroups.length; gi++) {
                        const [, idxs] = rGroups[gi]!
                        const gDelta = 2n * BigInt(idxs.length)
                        if (gDelta > absDiff) continue
                        let ok = true
                        for (const idx of idxs) {
                          const ns = chosenShifts[idx]! + sign * 2n
                          if (ns < rBounds[idx]!.minS || ns > rBounds[idx]!.maxS) {
                            ok = false
                            break
                          }
                        }
                        if (!ok) continue
                        const idx0 = idxs[0]!
                        const err = (rBounds[idx0]!.abs - chosenShifts[idx0]!) * absSum - remRes * rBounds[idx0]!.abs
                        if (bestG === -1 || (sign > 0n ? err > bestErr : err < bestErr)) {
                          bestG = gi
                          bestErr = err
                        }
                      }
                      if (bestG !== -1) {
                        const [, idxs] = rGroups[bestG]!
                        for (const idx of idxs) chosenShifts[idx] = chosenShifts[idx]! + sign * 2n
                        diff -= sign * 2n * BigInt(idxs.length)
                        moved = true
                      } else if (absDiff <= 16n && rGroups.length >= 2) {
                        // 2. Pairwise group adjustment: k1*2*c1 + k2*2*c2 === diff
                        for (let g1 = 0; g1 < rGroups.length && !moved; g1++) {
                          const [, idxs1] = rGroups[g1]!
                          const c1 = BigInt(idxs1.length)
                          for (let g2 = g1 + 1; g2 < rGroups.length && !moved; g2++) {
                            const [, idxs2] = rGroups[g2]!
                            const c2 = BigInt(idxs2.length)
                            for (const k1 of [1n, -1n, 2n, -2n, 3n, -3n]) {
                              const rem = diff - k1 * 2n * c1
                              if (rem % (2n * c2) !== 0n) continue
                              const k2 = rem / (2n * c2)
                              if (k2 < -4n || k2 > 4n) continue
                              let ok = true
                              for (const idx of idxs1) {
                                const ns = chosenShifts[idx]! + k1 * 2n
                                if (ns < rBounds[idx]!.minS || ns > rBounds[idx]!.maxS) ok = false
                              }
                              for (const idx of idxs2) {
                                const ns = chosenShifts[idx]! + k2 * 2n
                                if (ns < rBounds[idx]!.minS || ns > rBounds[idx]!.maxS) ok = false
                              }
                              if (ok) {
                                for (const idx of idxs1) chosenShifts[idx] = chosenShifts[idx]! + k1 * 2n
                                for (const idx of idxs2) chosenShifts[idx] = chosenShifts[idx]! + k2 * 2n
                                diff = 0n
                                moved = true
                                break
                              }
                            }
                          }
                        }
                      }
                      if (!moved) break
                    }
                    while (diff !== 0n) {
                      if (diff > 0n) {
                        let activeCount = 0n
                        for (let i = 0; i < rBounds.length; i++) {
                          if (chosenShifts[i]! + 2n <= rBounds[i]!.maxS) activeCount++
                        }
                        if (activeCount === 0n) break
                        if (diff >= 4n * activeCount) {
                          const unit = ((diff / activeCount) / 2n) * 2n
                          let progressed = false
                          for (let i = 0; i < rBounds.length && diff > 0n; i++) {
                            const room = rBounds[i]!.maxS - chosenShifts[i]!
                            if (room < 2n) continue
                            let add = unit < room ? unit : room
                            if (add > diff) add = diff
                            add = (add / 2n) * 2n
                            if (add >= 2n) {
                              chosenShifts[i] = chosenShifts[i]! + add
                              diff -= add
                              progressed = true
                            }
                          }
                          if (!progressed) break
                        } else {
                          let bestIdx = -1
                          let bestErr = 0n
                          for (const pass of [0, 1]) {
                            for (let i = 0; i < rBounds.length; i++) {
                              if (pass === 0 && (rAbsCounts.get(rBounds[i]!.abs) ?? 0) > 1) continue
                              if (chosenShifts[i]! + 2n > rBounds[i]!.maxS) continue
                              const err = (rBounds[i]!.abs - chosenShifts[i]!) * absSum - remRes * rBounds[i]!.abs
                              if (bestIdx === -1 || err > bestErr) {
                                bestIdx = i
                                bestErr = err
                              }
                            }
                            if (bestIdx !== -1) break
                          }
                          if (bestIdx === -1) break
                          chosenShifts[bestIdx] = chosenShifts[bestIdx]! + 2n
                          diff -= 2n
                        }
                      } else {
                        const need = -diff
                        let activeCount = 0n
                        for (let i = 0; i < rBounds.length; i++) {
                          if (chosenShifts[i]! - 2n >= rBounds[i]!.minS) activeCount++
                        }
                        if (activeCount === 0n) break
                        if (need >= 4n * activeCount) {
                          const unit = ((need / activeCount) / 2n) * 2n
                          let progressed = false
                          for (let i = 0; i < rBounds.length && diff < 0n; i++) {
                            const room = chosenShifts[i]! - rBounds[i]!.minS
                            if (room < 2n) continue
                            let sub = unit < room ? unit : room
                            if (sub > -diff) sub = -diff
                            sub = (sub / 2n) * 2n
                            if (sub >= 2n) {
                              chosenShifts[i] = chosenShifts[i]! - sub
                              diff += sub
                              progressed = true
                            }
                          }
                          if (!progressed) break
                        } else {
                          let bestIdx = -1
                          let bestErr = 0n
                          for (const pass of [0, 1]) {
                            for (let i = 0; i < rBounds.length; i++) {
                              if (pass === 0 && (rAbsCounts.get(rBounds[i]!.abs) ?? 0) > 1) continue
                              if (chosenShifts[i]! - 2n < rBounds[i]!.minS) continue
                              const err = (rBounds[i]!.abs - chosenShifts[i]!) * absSum - remRes * rBounds[i]!.abs
                              if (bestIdx === -1 || err < bestErr) {
                                bestIdx = i
                                bestErr = err
                              }
                            }
                            if (bestIdx !== -1) break
                          }
                          if (bestIdx === -1) break
                          chosenShifts[bestIdx] = chosenShifts[bestIdx]! - 2n
                          diff += 2n
                        }
                      }
                    }
                    if (diff !== 0n) return false
                    // Preserve strict ordering of residuals for distinct unique magnitudes when room permits.
                    for (let i = 0; i < rBounds.length; i++) {
                      if ((rAbsCounts.get(rBounds[i]!.abs) ?? 0) > 1) continue
                      for (let j = i + 1; j < rBounds.length; j++) {
                        if ((rAbsCounts.get(rBounds[j]!.abs) ?? 0) > 1) continue
                        const ai = rBounds[i]!.abs
                        const aj = rBounds[j]!.abs
                        if (ai === aj) continue
                        const lo = ai < aj ? i : j
                        const hi = ai < aj ? j : i
                        const resLo = rBounds[lo]!.abs - chosenShifts[lo]!
                        const resHi = rBounds[hi]!.abs - chosenShifts[hi]!
                        if (
                          resLo >= resHi &&
                          chosenShifts[lo]! + 2n <= rBounds[lo]!.maxS &&
                          chosenShifts[hi]! - 2n >= rBounds[hi]!.minS
                        ) {
                          chosenShifts[lo] = chosenShifts[lo]! + 2n
                          chosenShifts[hi] = chosenShifts[hi]! - 2n
                        }
                      }
                    }
                    for (let i = 0; i < rBounds.length; i++) {
                      const b = rBounds[i]!
                      const chosen = chosenShifts[i]!
                      shiftByKey.set(b.key, chosen)
                      if (!shiftByAbs.has(b.abs)) shiftByAbs.set(b.abs, chosen)
                      handledRestKeys.add(b.key)
                    }
                    if (fixedShift === 0n && rBounds.length >= 2) handledSubsets.push(rBounds)
                    return true
                  }
                  const nonArcCount = compNonArcCount
                  const maxCancelDiff = nonOverSum + nonArcCount
                  if (restMany.length >= 2) {
                    let restAbsSum = 0n
                    for (const item of restMany) restAbsSum += item.abs
                    const fullDiff = singleAbs > restAbsSum ? singleAbs - restAbsSum : restAbsSum - singleAbs
                    if (fullDiff <= maxCancelDiff) {
                      distributeShift(restMany)
                    } else {
                      // Group restMany by distinct magnitude so duplicate counts don't blow up subset search
                      const byAbs = new Map<
                        bigint,
                        Array<{ readonly key: string; readonly needed: bigint; readonly abs: bigint }>
                      >()
                      for (const it of restMany) {
                        const list = byAbs.get(it.abs)
                        if (list !== undefined) list.push(it)
                        else byAbs.set(it.abs, [it])
                      }
                      const groups = Array.from(byAbs.entries())
                      if (groups.length <= 16) {
                        const picked: Array<{ readonly key: string; readonly needed: bigint; readonly abs: bigint }> =
                          []
                        let visits = 0
                        const searchGroups = (gIdx: number, accSum: bigint, hasUnhandled: boolean): boolean => {
                          if (++visits > 20000) return false
                          if (picked.length >= 2 && hasUnhandled) {
                            const d = singleAbs > accSum ? singleAbs - accSum : accSum - singleAbs
                            if (d <= maxCancelDiff && distributeShift(picked)) return true
                          }
                          if (gIdx >= groups.length) return false
                          const [absVal, items] = groups[gIdx]!
                          // Prefer unhandled items first within each group so overlapping subsets still find unhandled members
                          const ordered = [
                            ...Arr.filter(items, (it) => !handledRestKeys.has(it.key)),
                            ...Arr.filter(items, (it) => handledRestKeys.has(it.key))
                          ]
                          for (let cnt = ordered.length; cnt >= 0; cnt--) {
                            const nextSum = accSum + absVal * BigInt(cnt)
                            if (nextSum > singleAbs + maxCancelDiff) continue
                            let nextUnhandled = hasUnhandled
                            for (let c = 0; c < cnt; c++) {
                              const it = ordered[c]!
                              picked.push(it)
                              if (!handledRestKeys.has(it.key)) nextUnhandled = true
                            }
                            if (searchGroups(gIdx + 1, nextSum, nextUnhandled)) return true
                            picked.length -= cnt
                          }
                          return false
                        }
                        while (searchGroups(0, 0n, false)) {
                          picked.length = 0
                        }
                      }
                    }
                  }
                  let unshiftedRestSum = 0n
                  for (const item of restMany) {
                    if (!handledRestKeys.has(item.key) && item.needed <= maxPerEntry && item.abs * 2n < pairTarget) {
                      unshiftedRestSum += item.abs
                    }
                  }
                  const collideMargin = maxCancelDiff + unshiftedRestSum
                  for (const item of restMany) {
                    if (handledRestKeys.has(item.key)) continue
                    const sameAbsShift = shiftByAbs.get(item.abs)
                    if (sameAbsShift !== undefined && item.abs - sameAbsShift >= floor) {
                      shiftByKey.set(item.key, sameAbsShift)
                      continue
                    }
                    let s = item.needed > maxPerEntry ? ((item.needed - maxPerEntry + 1n) / 2n) * 2n : 0n
                    const res = item.abs - s
                    const dist = res > pairTarget ? res - pairTarget : pairTarget - res
                    if (dist <= collideMargin) {
                      // Move residual strictly below pairTarget - collideMargin to avoid cancelling
                      // with pairTarget + any combination of non-overflowing arcs, unshifted rest, or non-arc polygons.
                      const desired = pairTarget - collideMargin - 2n
                      if (desired >= 2n && item.abs > desired) {
                        const bumped = ((item.abs - desired + 1n) / 2n) * 2n
                        if (item.abs - bumped >= 2n) s = bumped
                      } else if (item.abs - (s + 2n) >= 2n) {
                        s += 2n
                      }
                    }
                    if (s > 0n && item.abs - s >= 2n) shiftByKey.set(item.key, s)
                  }
                  // Verify no subset of manyList (including pairShift-shifted + handled + unhandled)
                  // falsely sums to pairTarget ± maxCancelDiff; break collisions by bumping an unhandled
                  // restMany member or transferring shift within a disjoint handled cancelling subset.
                  const restManyKeys = new Set(Arr.map(restMany, (it) => it.key))
                  const restAbsCounts = new Map<bigint, number>()
                  for (const it of restMany) restAbsCounts.set(it.abs, (restAbsCounts.get(it.abs) ?? 0) + 1)
                  if (Num.between(manyList.length, { minimum: 2, maximum: 12 })) {
                    const bumpStep = ((maxCancelDiff + 3n) / 2n) * 2n
                    for (let attempt = 0; attempt < 16; attempt++) {
                      let collidedMask = 0
                      const subsetCount = 1 << manyList.length
                      for (let mask = 1; mask < subsetCount; mask++) {
                        let rSum = 0n
                        let origSum = 0n
                        for (let i = 0; i < manyList.length; i++) {
                          if ((mask & (1 << i)) === 0) continue
                          const it = manyList[i]!
                          origSum += it.abs
                          rSum += it.abs - (shiftByKey.get(it.key) ?? 0n)
                        }
                        const origDist = origSum > singleAbs ? origSum - singleAbs : singleAbs - origSum
                        if (origDist <= maxCancelDiff) continue
                        const rDist = rSum > pairTarget ? rSum - pairTarget : pairTarget - rSum
                        if (rDist <= maxCancelDiff) {
                          collidedMask = mask
                          break
                        }
                      }
                      if (collidedMask === 0) break
                      let bumped = false
                      for (let i = 0; i < manyList.length; i++) {
                        if ((collidedMask & (1 << i)) === 0) continue
                        const it = manyList[i]!
                        if (!restManyKeys.has(it.key) || handledRestKeys.has(it.key)) continue
                        const curS = shiftByKey.get(it.key) ?? 0n
                        const step = it.abs - (curS + bumpStep) >= 2n ? bumpStep : 2n
                        if (it.abs - (curS + step) >= 2n) {
                          shiftByKey.set(it.key, curS + step)
                          bumped = true
                          break
                        }
                      }
                      if (!bumped) {
                        const collidedKeys = new Set<string>()
                        for (let i = 0; i < manyList.length; i++) {
                          if ((collidedMask & (1 << i)) !== 0) collidedKeys.add(manyList[i]!.key)
                        }
                        for (const hs of handledSubsets) {
                          let inItem:
                            | {
                              readonly key: string
                              readonly abs: bigint
                              readonly minS: bigint
                              readonly maxS: bigint
                            }
                            | undefined
                          let outItem:
                            | {
                              readonly key: string
                              readonly abs: bigint
                              readonly minS: bigint
                              readonly maxS: bigint
                            }
                            | undefined
                          for (const b of hs) {
                            if ((restAbsCounts.get(b.abs) ?? 0) > 1) continue
                            if (collidedKeys.has(b.key)) {
                              if (inItem === undefined) inItem = b
                            } else if (outItem === undefined) {
                              outItem = b
                            }
                          }
                          if (inItem === undefined || outItem === undefined || inItem.abs === outItem.abs) continue
                          const inS = shiftByKey.get(inItem.key) ?? 0n
                          const outS = shiftByKey.get(outItem.key) ?? 0n
                          for (const delta of [bumpStep, -bumpStep, 2n, -2n]) {
                            const nextIn = inS - delta
                            const nextOut = outS + delta
                            if (
                              nextIn >= inItem.minS && nextIn <= inItem.maxS &&
                              nextOut >= outItem.minS && nextOut <= outItem.maxS
                            ) {
                              shiftByKey.set(inItem.key, nextIn)
                              shiftByKey.set(outItem.key, nextOut)
                              bumped = true
                              break
                            }
                          }
                          if (bumped) break
                        }
                      }
                      if (!bumped) {
                        // Try adjusting a pairShift-shifted colliding member (and all equal-magnitude peers)
                        // that is NOT a 1:1 cancelling partner of singleAbs.
                        for (let i = 0; i < manyList.length && !bumped; i++) {
                          if ((collidedMask & (1 << i)) === 0) continue
                          const it = manyList[i]!
                          if (restManyKeys.has(it.key)) continue
                          const singleDist = it.abs > singleAbs ? it.abs - singleAbs : singleAbs - it.abs
                          if (singleDist <= maxCancelDiff) continue
                          const curS = shiftByKey.get(it.key) ?? 0n
                          const peers = Arr.filter(
                            manyList,
                            (m) =>
                              !restManyKeys.has(m.key) && m.abs === it.abs && (shiftByKey.get(m.key) ?? 0n) === curS
                          )
                          for (const delta of [-bumpStep, bumpStep, -2n, 2n]) {
                            const nextS = curS + delta
                            if (nextS < 0n) continue
                            let allOk = true
                            for (const p of peers) {
                              if (p.abs - nextS < floor || p.needed - nextS > maxPerEntry) {
                                allOk = false
                                break
                              }
                            }
                            if (allOk) {
                              for (const p of peers) shiftByKey.set(p.key, nextS)
                              bumped = true
                              break
                            }
                          }
                        }
                      }
                      if (!bumped) {
                        // All colliding members are pairShift-shifted (e.g. [40000,-34540,-34540]):
                        // increasing pairShift by delta shifts a k>=2 subset by -k*delta vs -delta on
                        // pairTarget, breaking the collision while preserving every 1:1 difference
                        // and every handled/duplicate-magnitude cancellation.
                        const pairShifted = Arr.filter(manyList, (it) => !restManyKeys.has(it.key))
                        // Compute LCM of 2*minGroupCount across handledSubsets so delta splits evenly
                        // across every handledSubset's chosen magnitude group without breaking its sum.
                        let hsMod = 2n
                        for (const hs of handledSubsets) {
                          const hsCounts = new Map<bigint, bigint>()
                          for (const b of hs) hsCounts.set(b.abs, (hsCounts.get(b.abs) ?? 0n) + 1n)
                          let minC = 0n
                          for (const c of hsCounts.values()) {
                            if (minC === 0n || c < minC) minC = c
                          }
                          if (minC > 1n) {
                            const need = 2n * minC
                            hsMod = (hsMod / gcdBig(hsMod, need)) * need
                          }
                        }
                        const deltaCand1 = ((bumpStep + hsMod - 1n) / hsMod) * hsMod
                        for (const delta of deltaCand1 === hsMod ? [hsMod] : [deltaCand1, hsMod]) {
                          if (pairTarget - delta < floor) continue
                          let ok = true
                          for (const it of pairShifted) {
                            const curS = shiftByKey.get(it.key) ?? 0n
                            if (it.abs - (curS + delta) < floor) {
                              ok = false
                              break
                            }
                          }
                          const hsUpdates = new Map<string, bigint>()
                          for (const hs of handledSubsets) {
                            const hsCounts = new Map<bigint, bigint>()
                            for (const b of hs) hsCounts.set(b.abs, (hsCounts.get(b.abs) ?? 0n) + 1n)
                            let chosenAbs: bigint | undefined
                            let chosenStep = 0n
                            for (const pass of [0, 1]) {
                              for (const [mAbs, mCnt] of hsCounts.entries()) {
                                if (pass === 0 && (restAbsCounts.get(mAbs) ?? 0) > Number(mCnt)) continue
                                if (delta % (2n * mCnt) !== 0n) continue
                                const step = delta / mCnt
                                let groupOk = true
                                for (const b of hs) {
                                  if (b.abs !== mAbs) continue
                                  const curS = shiftByKey.get(b.key) ?? 0n
                                  if (curS + step > b.maxS || hsUpdates.has(b.key)) {
                                    groupOk = false
                                    break
                                  }
                                }
                                if (groupOk) {
                                  chosenAbs = mAbs
                                  chosenStep = step
                                  break
                                }
                              }
                              if (chosenAbs !== undefined) break
                            }
                            if (chosenAbs === undefined) {
                              ok = false
                              break
                            }
                            let baseS: bigint | undefined
                            for (const b of hs) {
                              if (b.abs !== chosenAbs) continue
                              baseS = shiftByKey.get(b.key) ?? 0n
                              hsUpdates.set(b.key, chosenStep)
                            }
                            for (const it of restMany) {
                              if (
                                it.abs === chosenAbs && !hsUpdates.has(it.key) &&
                                (shiftByKey.get(it.key) ?? 0n) === baseS
                              ) {
                                if (it.abs - ((baseS ?? 0n) + chosenStep) < floor) {
                                  ok = false
                                  break
                                }
                                hsUpdates.set(it.key, chosenStep)
                              }
                            }
                            if (!ok) break
                          }
                          if (!ok) continue
                          pairShift += delta
                          pairTarget -= delta
                          shiftByKey.set(singleKey, pairShift)
                          for (const it of pairShifted) shiftByKey.set(it.key, (shiftByKey.get(it.key) ?? 0n) + delta)
                          for (const [hk, step] of hsUpdates.entries()) {
                            shiftByKey.set(hk, (shiftByKey.get(hk) ?? 0n) + step)
                          }
                          bumped = true
                          break
                        }
                      }
                      if (!bumped) break
                    }
                  }
                  canUniformShift = true
                }
              } else if (hasOverflow && !exactSolved && overPosCount >= 2 && overPosCount === overNegCount) {
                // Balanced k:k overflowing opposite-sign group: subtracting the same even shift S
                // from every overflowing entry (or per-pair even shift S_i when scales differ)
                // preserves balanced subset sums and all parities. Avoid any shift S that falls in
                // a forbidden interval where an unbalanced non-zero subset could cancel with non-over entries.
                const floor = nonOverSum + 2n
                const overEntries: Array<
                  { readonly key: string; readonly st: bigint; readonly abs: bigint; readonly needed: bigint }
                > = []
                let nonOverPosSum = 0n
                let nonOverNegSum = 0n
                for (const [key, t] of compTotals.entries()) {
                  const orient = compArc.get(key)!.orient
                  const direct = compDirect.get(key)?.turns ?? 0n
                  const st = (t / gcdDiv) * orient
                  const neededRaw = t / gcdDiv - direct
                  const neededAbs = neededRaw < 0n ? -neededRaw : neededRaw
                  const abs = st < 0n ? -st : st
                  if (neededAbs > maxPerEntry) {
                    overEntries.push({ key, st, abs, needed: neededAbs })
                  } else if (st > 0n) {
                    nonOverPosSum += st
                  } else if (st < 0n) {
                    nonOverNegSum += -st
                  }
                }
                for (const [key, dEntry] of compDirect.entries()) {
                  if (compTotals.has(key) || dEntry.turns === 0n) continue
                  const dw = dEntry.turns * dEntry.orient
                  if (dw > 0n) nonOverPosSum += dw
                  else nonOverNegSum += -dw
                }
                const ceilDivPos = (a: bigint, b: bigint): bigint => a >= 0n ? (a + b - 1n) / b : -((-a) / b)
                const floorDivPos = (a: bigint, b: bigint): bigint => a >= 0n ? a / b : -((-a + b - 1n) / b)
                const pickSafeShift = (
                  minS: bigint,
                  maxS: bigint,
                  ranges: Array<readonly [bigint, bigint]>
                ): bigint | undefined => {
                  if (minS > maxS) return undefined
                  ranges.sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))
                  let s = minS
                  for (const [lo, hi] of ranges) {
                    if (hi < s) continue
                    if (lo > s) break
                    s = ((hi + 2n) / 2n) * 2n
                    if (s > maxS) return undefined
                  }
                  return s <= maxS ? s : undefined
                }
                const minShift = maxOverNeeded > maxPerEntry ? ((maxOverNeeded - maxPerEntry + 1n) / 2n) * 2n : 0n
                const maxShift = minOverAbs >= floor ? ((minOverAbs - floor) / 2n) * 2n : -1n
                let uniformOk = false
                if (minShift > 0n && minShift <= maxShift) {
                  const ranges: Array<readonly [bigint, bigint]> = []
                  if (overEntries.length <= 12) {
                    const subsetCount = 1 << overEntries.length
                    for (let mask = 1; mask < subsetCount; mask++) {
                      let sum = 0n
                      let signBal = 0n
                      for (let i = 0; i < overEntries.length; i++) {
                        if ((mask & (1 << i)) === 0) continue
                        const entry = overEntries[i]!
                        sum += entry.st
                        signBal += entry.st > 0n ? 1n : -1n
                      }
                      if (signBal === 0n) continue
                      // sum + d - signBal * shift = 0 for d in [-nonOverNegSum, +nonOverPosSum]
                      const lo = signBal > 0n
                        ? ceilDivPos(sum - nonOverNegSum, signBal)
                        : ceilDivPos(-sum - nonOverPosSum, -signBal)
                      const hi = signBal > 0n
                        ? floorDivPos(sum + nonOverPosSum, signBal)
                        : floorDivPos(-sum + nonOverNegSum, -signBal)
                      if (lo <= hi && hi >= minShift && lo <= maxShift) ranges.push([lo, hi])
                    }
                  }
                  const chosen = pickSafeShift(minShift, maxShift, ranges)
                  if (chosen !== undefined) {
                    for (const item of overEntries) shiftByKey.set(item.key, chosen)
                    canUniformShift = true
                    uniformOk = true
                  }
                }
                if (!uniformOk) {
                  // Scales differ across pairs (e.g. [20000,-19996,40000,-40001,-4] or [26000,-26000,20000,-32001]):
                  // greedily match closest-magnitude opposite-sign pairs that admit a shared even shift,
                  // then resolve remaining unmatched entries independently while avoiding subset collisions.
                  const posOver = Arr.filter(overEntries, (e) => e.st > 0n)
                  const negOver = Arr.filter(overEntries, (e) => e.st < 0n)
                  const usedPos = new Set<number>()
                  const usedNeg = new Set<number>()
                  type PairCand = {
                    readonly pi: number
                    readonly ni: number
                    readonly diff: bigint
                    readonly pMin: bigint
                    readonly pMax: bigint
                  }
                  const cands: Array<PairCand> = []
                  for (let pi = 0; pi < posOver.length; pi++) {
                    const p = posOver[pi]!
                    for (let ni = 0; ni < negOver.length; ni++) {
                      const q = negOver[ni]!
                      const pairMaxNeeded = p.needed > q.needed ? p.needed : q.needed
                      const pairMinAbs = p.abs < q.abs ? p.abs : q.abs
                      const pMin = pairMaxNeeded > maxPerEntry ? ((pairMaxNeeded - maxPerEntry + 1n) / 2n) * 2n : 2n
                      const pMax = pairMinAbs >= floor ? ((pairMinAbs - floor) / 2n) * 2n : -1n
                      if (pMin <= pMax) {
                        const d = p.abs > q.abs ? p.abs - q.abs : q.abs - p.abs
                        cands.push({ pi, ni, diff: d, pMin, pMax })
                      }
                    }
                  }
                  cands.sort((a, b) => (a.diff < b.diff ? -1 : a.diff > b.diff ? 1 : 0))
                  const matchedPairs: Array<PairCand> = []
                  for (const c of cands) {
                    if (usedPos.has(c.pi) || usedNeg.has(c.ni)) continue
                    usedPos.add(c.pi)
                    usedNeg.add(c.ni)
                    matchedPairs.push(c)
                  }
                  const singles: Array<
                    { readonly key: string; readonly st: bigint; readonly abs: bigint; readonly needed: bigint }
                  > = []
                  for (let pi = 0; pi < posOver.length; pi++) {
                    if (!usedPos.has(pi)) singles.push(posOver[pi]!)
                  }
                  for (let ni = 0; ni < negOver.length; ni++) {
                    if (!usedNeg.has(ni)) singles.push(negOver[ni]!)
                  }
                  const assigned: Array<readonly [string, bigint]> = []
                  const resolvedValues: Array<bigint> = []
                  const pairShiftByAbs = new Map<bigint, bigint>()
                  let allPairsOk = matchedPairs.length >= 1
                  for (let i = 0; i < matchedPairs.length && allPairsOk; i++) {
                    const mp = matchedPairs[i]!
                    const p = posOver[mp.pi]!
                    const q = negOver[mp.ni]!
                    // Include both already-resolved values AND invariant future pair sums (p_j + q_j)
                    // so a shift cannot collide with a subset containing both members of another pair.
                    const fixedVals: Array<bigint> = [...resolvedValues]
                    for (let j = i + 1; j < matchedPairs.length; j++) {
                      const fm = matchedPairs[j]!
                      const pSum = posOver[fm.pi]!.st + negOver[fm.ni]!.st
                      if (pSum !== 0n) fixedVals.push(pSum)
                    }
                    const ranges: Array<readonly [bigint, bigint]> = []
                    if (fixedVals.length <= 12) {
                      const rCount = 1 << fixedVals.length
                      for (let rMask = 0; rMask < rCount; rMask++) {
                        let rSum = 0n
                        for (let j = 0; j < fixedVals.length; j++) {
                          if ((rMask & (1 << j)) !== 0) rSum += fixedVals[j]!
                        }
                        const loP = p.st + rSum - nonOverNegSum
                        const hiP = p.st + rSum + nonOverPosSum
                        if (loP <= hiP && hiP >= mp.pMin && loP <= mp.pMax) ranges.push([loP, hiP])
                        const loQ = -q.st - rSum - nonOverPosSum
                        const hiQ = -q.st - rSum + nonOverNegSum
                        if (loQ <= hiQ && hiQ >= mp.pMin && loQ <= mp.pMax) ranges.push([loQ, hiQ])
                      }
                    }
                    const chosen = pickSafeShift(mp.pMin, mp.pMax, ranges)
                    if (chosen === undefined) {
                      allPairsOk = false
                      break
                    }
                    assigned.push([p.key, chosen], [q.key, chosen])
                    if (!pairShiftByAbs.has(p.abs)) pairShiftByAbs.set(p.abs, chosen)
                    if (!pairShiftByAbs.has(q.abs)) pairShiftByAbs.set(q.abs, chosen)
                    resolvedValues.push(p.abs - chosen, -(q.abs - chosen))
                  }
                  for (let i = 0; i < singles.length && allPairsOk; i++) {
                    const e = singles[i]!
                    const eMin = e.needed > maxPerEntry ? ((e.needed - maxPerEntry + 1n) / 2n) * 2n : 2n
                    const eMax = e.abs >= floor ? ((e.abs - floor) / 2n) * 2n : -1n
                    const reused = pairShiftByAbs.get(e.abs)
                    let chosen: bigint | undefined
                    if (reused !== undefined && reused >= eMin && reused <= eMax) {
                      chosen = reused
                    } else {
                      const ranges: Array<readonly [bigint, bigint]> = []
                      if (resolvedValues.length <= 12) {
                        const rCount = 1 << resolvedValues.length
                        for (let rMask = 0; rMask < rCount; rMask++) {
                          let rSum = 0n
                          for (let j = 0; j < resolvedValues.length; j++) {
                            if ((rMask & (1 << j)) !== 0) rSum += resolvedValues[j]!
                          }
                          const lo = e.st > 0n ? e.st + rSum - nonOverNegSum : -e.st - rSum - nonOverPosSum
                          const hi = e.st > 0n ? e.st + rSum + nonOverPosSum : -e.st - rSum + nonOverNegSum
                          if (lo <= hi && hi >= eMin && lo <= eMax) ranges.push([lo, hi])
                        }
                      }
                      chosen = pickSafeShift(eMin, eMax, ranges)
                    }
                    if (chosen === undefined) {
                      allPairsOk = false
                      break
                    }
                    assigned.push([e.key, chosen])
                    resolvedValues.push(e.st > 0n ? e.abs - chosen : -(e.abs - chosen))
                  }
                  if (allPairsOk) {
                    for (const [k, s] of assigned) shiftByKey.set(k, s)
                    canUniformShift = true
                  }
                }
              }
              const bigMags: Array<bigint> = []
              const rankReserve = hasOverflow && !canUniformShift ? entryCount * 2n + 2n : 0n
              const rankThreshold = maxPerEntry > rankReserve + 2n ? maxPerEntry - rankReserve : maxPerEntry
              if (hasOverflow && !canUniformShift && rankThreshold < maxPerEntry) {
                for (const t of compTotals.values()) {
                  const a = (t < 0n ? -t : t) / gcdDiv
                  if (a > rankThreshold && !bigMags.includes(a)) bigMags.push(a)
                }
                bigMags.sort((a, b) => (a < b ? -1 : a > b ? 1 : 0))
              }
              let totalEmitted = 0n
              for (const [key, entry] of compArc.entries()) {
                const direct = compDirect.get(key)?.turns ?? 0n
                const total = compTotals.get(key)! / gcdDiv
                const absT = total < 0n ? -total : total
                let target: bigint
                if (!hasOverflow) {
                  target = total
                } else if (exactSolved) {
                  target = exactTargets.get(key)!
                } else if (canUniformShift) {
                  const deltaShift = shiftByKey.get(key) ?? 0n
                  const shifted = absT - deltaShift
                  target = total < 0n ? -shifted : shifted
                } else if (absT <= rankThreshold) {
                  target = total
                } else if (bigMags.length > 0) {
                  const rank = BigInt(bigMags.indexOf(absT))
                  let cap = rankThreshold + 2n + rank * 2n
                  if ((cap % 2n) !== (absT % 2n)) cap = cap > 1n ? cap - 1n : 1n
                  if (cap > maxPerEntry) {
                    cap = maxPerEntry
                    if ((cap % 2n) !== (absT % 2n)) cap = cap > 1n ? cap - 1n : 1n
                  }
                  target = total < 0n ? -cap : cap
                } else {
                  let cap = maxPerEntry
                  if ((cap % 2n) !== (absT % 2n)) cap = cap > 1n ? cap - 1n : 1n
                  target = total < 0n ? -cap : cap
                }
                const needed = target - direct
                if (needed === 0n) {
                  if (direct === 0n && totalEmitted + 2n <= maxTotalLoops) {
                    pathParts.push(entry.ccwLoop, entry.cwLoop)
                    totalEmitted += 2n
                  }
                } else {
                  const absN = needed < 0n ? -needed : needed
                  let cappedBig = !hasOverflow || exactSolved ? absN : absN <= maxPerEntry ? absN : maxPerEntry
                  if ((cappedBig % 2n) !== (absN % 2n)) cappedBig = cappedBig > 1n ? cappedBig - 1n : 1n
                  const remaining = maxTotalLoops - totalEmitted
                  if (cappedBig > remaining) {
                    cappedBig = remaining
                    if ((cappedBig % 2n) !== (absN % 2n) && cappedBig > 1n) cappedBig -= 1n
                  }
                  const cappedN = Number(cappedBig)
                  const loop = needed > 0n ? entry.ccwLoop : entry.cwLoop
                  for (let t = 0; t < cappedN; t++) pathParts.push(loop)
                  totalEmitted += cappedBig
                }
              }
            }
            // Compute bounding boxes of any non-arc figures in pathParts so disjoint shapes
            // (e.g. a rectangle outside the circles) never disable per-component RREF/GCD/isolation.
            type NonArcBox = {
              readonly minX: number
              readonly minY: number
              readonly maxX: number
              readonly maxY: number
              readonly weight: bigint
            }
            const nonArcBoxes: Array<NonArcBox> = []
            let unknownNonArcWeight = 0n
            // Group pathParts into complete connected figures (splitting on new M/m moveto or after Z)
            // so multi-record figures built with MoveTo + LineTo + CloseFigure get their full enclosing AABB.
            let figParts: Array<string> = []
            let figHasNonArc = false
            const flushFig = (): void => {
              if (figParts.length === 0) return
              if (figHasNonArc) {
                const full = Arr.join(figParts, "")
                let mCount = 0
                for (let ci = 0; ci < full.length; ci++) {
                  const ch = full[ci]
                  if (ch === "M" || ch === "m") mCount++
                }
                const weight = BigInt(Math.max(1, mCount))
                const pb = pathBounds(full)
                if (pb === undefined) {
                  unknownNonArcWeight += weight
                } else {
                  nonArcBoxes.push({ minX: pb[0], minY: pb[1], maxX: pb[2], maxY: pb[3], weight })
                }
              }
              figParts = []
              figHasNonArc = false
            }
            for (let idx = 0; idx < pathParts.length; idx++) {
              const d = pathParts[idx]!
              const startsMove = d.length > 0 && (d[0] === "M" || d[0] === "m")
              if (startsMove && figParts.length > 0) flushFig()
              figParts.push(d)
              if (!pathArcPartIndices.has(idx)) figHasNonArc = true
              if (d === "Z" || d === "z") flushFig()
            }
            flushFig()
            if (unknownNonArcWeight === 0n && pathArcTurns.size >= 1) {
              // Partition ellipses into geometrically overlapping connected components by exact
              // device-space AABB so disjoint components (and disjoint non-arc shapes) never interfere.
              type BoxNode = {
                readonly key: string
                readonly minX: number
                readonly maxX: number
                readonly minY: number
                readonly maxY: number
              }
              const nodes: Array<BoxNode> = []
              const seenKeys = new Set<string>()
              const addNode = (
                key: string,
                e: {
                  readonly cx: number
                  readonly cy: number
                  readonly ux: number
                  readonly uy: number
                  readonly vx: number
                  readonly vy: number
                }
              ): void => {
                if (seenKeys.has(key)) return
                seenKeys.add(key)
                const hw = Math.hypot(e.ux, e.vx)
                const hh = Math.hypot(e.uy, e.vy)
                nodes.push({ key, minX: e.cx - hw, maxX: e.cx + hw, minY: e.cy - hh, maxY: e.cy + hh })
              }
              for (const [key, e] of pathArcTurns.entries()) addNode(key, e)
              for (const [key, e] of pathDirectTurns.entries()) addNode(key, e)
              const visited = new Uint8Array(nodes.length)
              type ArcComp = {
                readonly compArc: typeof pathArcTurns
                readonly compDirect: typeof pathDirectTurns
                readonly compNonArcCount: bigint
                readonly minLoops: bigint
              }
              const comps: Array<ArcComp> = []
              for (let i = 0; i < nodes.length; i++) {
                if (visited[i] === 1) continue
                const queue: Array<number> = [i]
                visited[i] = 1
                const compArc: typeof pathArcTurns = new Map()
                const compDirect: typeof pathDirectTurns = new Map()
                const usedNonArc = new Set<number>()
                let compNonArcCount = 0n
                for (let qIdx = 0; qIdx < queue.length; qIdx++) {
                  const cur = nodes[queue[qIdx]!]!
                  const ae = pathArcTurns.get(cur.key)
                  if (ae !== undefined) compArc.set(cur.key, ae)
                  const de = pathDirectTurns.get(cur.key)
                  if (de !== undefined) compDirect.set(cur.key, de)
                  for (let ni = 0; ni < nonArcBoxes.length; ni++) {
                    if (usedNonArc.has(ni)) continue
                    const nb = nonArcBoxes[ni]!
                    if (
                      cur.maxX >= nb.minX - 1e-6 && nb.maxX >= cur.minX - 1e-6 &&
                      cur.maxY >= nb.minY - 1e-6 && nb.maxY >= cur.minY - 1e-6
                    ) {
                      usedNonArc.add(ni)
                      compNonArcCount += nb.weight
                    }
                  }
                  for (let j = 0; j < nodes.length; j++) {
                    if (visited[j] === 1) continue
                    const oth = nodes[j]!
                    if (
                      cur.maxX >= oth.minX - 1e-6 && oth.maxX >= cur.minX - 1e-6 &&
                      cur.maxY >= oth.minY - 1e-6 && oth.maxY >= cur.minY - 1e-6
                    ) {
                      visited[j] = 1
                      queue.push(j)
                    }
                  }
                }
                if (compArc.size > 0) {
                  let minLoops = 0n
                  if (compNonArcCount === 0n && compArc.size === 1 && compDirect.size === 0) {
                    for (const e of compArc.values()) minLoops = e.turns === 0n ? 2n : e.turns % 2n === 0n ? 2n : 1n
                  } else {
                    let g = 0n
                    if (compNonArcCount === 0n && compDirect.size === 0) {
                      for (const e of compArc.values()) {
                        if (e.turns !== 0n) g = g === 0n ? (e.turns < 0n ? -e.turns : e.turns) : gcdBig(g, e.turns)
                      }
                    }
                    const gd = g > 1n ? (g % 2n === 0n ? (g > 2n ? g / 2n : 1n) : g) : 1n
                    for (const [k, e] of compArc.entries()) {
                      const d = compDirect.get(k)?.turns ?? 0n
                      const st = (e.turns + d) / gd
                      const need = st - d
                      const absN = need < 0n ? -need : need
                      minLoops += absN === 0n && d === 0n ? 2n : absN
                    }
                  }
                  comps.push({ compArc, compDirect, compNonArcCount, minLoops })
                }
              }
              // Allocate global 32768-loop budget so non-overflowing components keep their exact
              // loop counts and only genuinely overflowing components share the remaining budget.
              let remBudget = 32768n
              let remArcCount = 0n
              const sortedComps = [...comps].sort((a, b) =>
                a.minLoops < b.minLoops ? -1 : a.minLoops > b.minLoops ? 1 : 0
              )
              for (const c of sortedComps) remArcCount += BigInt(c.compArc.size)
              for (const c of sortedComps) {
                const cArc = BigInt(c.compArc.size)
                const fairShare = remArcCount > 0n ? (remBudget * cArc) / remArcCount : remBudget
                const budget = c.minLoops <= fairShare ? c.minLoops : fairShare > 4n * cArc ? fairShare : 4n * cArc
                emitArcComponent(c.compArc, c.compDirect, budget, c.compNonArcCount)
                remBudget = remBudget > budget ? remBudget - budget : 0n
                remArcCount -= cArc
              }
            } else {
              let totalNonArc = unknownNonArcWeight
              for (const nb of nonArcBoxes) totalNonArc += nb.weight
              emitArcComponent(pathArcTurns, pathDirectTurns, 32768n, totalNonArc)
            }
          }
          pathArcTurns.clear()
        }
        pathDirectTurns.clear()
        pathDirectLoopCount = 0
        pathArcPartsCount = 0
        pathArcPartIndices.clear()
        inPath = false
        pathAtCp = false
        break
      case 68: // EMR_ABORTPATH
        inPath = false
        pathAtCp = false
        pathParts = []
        pathArcTurns.clear()
        pathDirectTurns.clear()
        pathDirectLoopCount = 0
        pathArcPartsCount = 0
        pathArcPartIndices.clear()
        break
      case 61: // EMR_CLOSEFIGURE
        if (inPath) {
          pathParts.push("Z")
          if (pathConnCollinear) {
            pathArcPartsCount++
            pathArcPartIndices.add(pathParts.length - 1)
          }
          pathAtCp = false
        }
        break
      case 62: // EMR_FILLPATH
      case 63: // EMR_STROKEANDFILLPATH
      case 64: // EMR_STROKEPATH
        if (pathParts.length > 0) {
          const d = Arr.join(pathParts, "")
          const f = rtype === 64 ? ` fill="none"` : fillAttrs(state)
          const st = rtype === 62 ? ` stroke="none"` : strokeAttrs(state, minStroke)
          emit(`<path${f}${st} d="${d}"/>`)
          pathParts = []
        }
        break
      case 67: // EMR_SELECTCLIPPATH
        if (pathParts.length > 0) {
          const iMode = rsize >= 12 ? view.getUint32(off + 8, true) : 1
          const d = Arr.join(pathParts, "")
          const rule = state.polyFillMode === 2 ? "nonzero" : "evenodd"
          applyEmfClip(d, rule, iMode)
          pathParts = []
        }
        break
      case 28: // EMR_SETMETARGN
        if (state.clipId !== undefined || state.maskId !== undefined) {
          state.metaClips = [
            ...state.metaClips,
            {
              clipId: state.clipId,
              maskId: state.maskId,
              clipRect: state.clipRect,
              offX: state.clipOffX,
              offY: state.clipOffY
            }
          ]
          state.clipId = undefined
          state.maskId = undefined
          state.clipRect = undefined
          state.clipOffX = 0
          state.clipOffY = 0
          resetMaskBounds()
        }
        break
      case 26: // EMR_OFFSETCLIPRGN
        if (rsize >= 16 && (state.clipId !== undefined || state.maskId !== undefined)) {
          const dxLog = view.getInt32(off + 8, true)
          const dyLog = view.getInt32(off + 12, true)
          const [ox0, oy0] = mapPt(state, 0, 0)
          const [ox1, oy1] = mapPt(state, dxLog, dyLog)
          const dx = ox1 - ox0
          const dy = oy1 - oy0
          if (dx !== 0 || dy !== 0) {
            totalEmfClipOffX += Math.abs(dx)
            totalEmfClipOffY += Math.abs(dy)
            if (
              state.clipRect !== undefined && state.maskId === undefined && state.clipOffX === 0 && state.clipOffY === 0
            ) {
              const l = state.clipRect[0] + dx
              const t = state.clipRect[1] + dy
              const r = state.clipRect[2] + dx
              const b = state.clipRect[3] + dy
              state.clipRect = [l, t, r, b]
              state.maskMinX = Math.min(state.maskMinX, l)
              state.maskMinY = Math.min(state.maskMinY, t)
              state.maskMaxX = Math.max(state.maskMaxX, r)
              state.maskMaxY = Math.max(state.maskMaxY, b)
              const id = `c${clipCount++}`
              defs.push(
                `<clipPath id="${id}"><rect x="${shown(l)}" y="${shown(t)}" width="${
                  shown(Math.max(0, r - l))
                }" height="${shown(Math.max(0, b - t))}"/></clipPath>`
              )
              state.clipId = id
            } else {
              state.clipOffX += dx
              state.clipOffY += dy
            }
          }
        }
        break
      case 29: // EMR_EXCLUDECLIPRECT
        if (rsize >= 24) {
          const rawL = view.getInt32(off + 8, true)
          const rawT = view.getInt32(off + 12, true)
          const rawR = view.getInt32(off + 16, true)
          const rawB = view.getInt32(off + 20, true)
          const p0 = mapPt(state, rawL, rawT)
          const p1 = mapPt(state, rawR, rawT)
          const p2 = mapPt(state, rawR, rawB)
          const p3 = mapPt(state, rawL, rawB)
          const d = `M${shown(p0[0])} ${shown(p0[1])}L${shown(p1[0])} ${shown(p1[1])}L${shown(p2[0])} ${shown(p2[1])}L${
            shown(p3[0])
          } ${shown(p3[1])}Z`
          applyEmfClip(d, "nonzero", 4)
        }
        break
      case 30: // EMR_INTERSECTCLIPRECT
        if (rsize >= 24) {
          const rawL = view.getInt32(off + 8, true)
          const rawT = view.getInt32(off + 12, true)
          const rawR = view.getInt32(off + 16, true)
          const rawB = view.getInt32(off + 20, true)
          if (state.m12 !== 0 || state.m21 !== 0) {
            const p0 = mapPt(state, rawL, rawT)
            const p1 = mapPt(state, rawR, rawT)
            const p2 = mapPt(state, rawR, rawB)
            const p3 = mapPt(state, rawL, rawB)
            const d = `M${shown(p0[0])} ${shown(p0[1])}L${shown(p1[0])} ${shown(p1[1])}L${shown(p2[0])} ${
              shown(p2[1])
            }L${shown(p3[0])} ${shown(p3[1])}Z`
            applyEmfClip(d, "nonzero", 1)
            break
          }
          const [x1, y1] = mapPt(state, rawL, rawT)
          const [x2, y2] = mapPt(state, rawR, rawB)
          let l = Math.min(x1, x2)
          let t = Math.min(y1, y2)
          let r = Math.max(x1, x2)
          let b = Math.max(y1, y2)
          if (state.maskId !== undefined || state.clipOffX !== 0 || state.clipOffY !== 0) {
            const d = `M${shown(l)} ${shown(t)}L${shown(r)} ${shown(t)}L${shown(r)} ${shown(b)}L${shown(l)} ${
              shown(b)
            }Z`
            applyEmfClip(d, "nonzero", 1)
          } else if (state.clipRect !== undefined) {
            l = Math.max(l, state.clipRect[0])
            t = Math.max(t, state.clipRect[1])
            const minR = Math.min(r, state.clipRect[2])
            const minB = Math.min(b, state.clipRect[3])
            r = minR < l ? l : minR
            b = minB < t ? t : minB
            state.clipRect = [l, t, r, b]
            const w = Math.max(0, r - l)
            const h = Math.max(0, b - t)
            const id = `c${clipCount++}`
            defs.push(
              `<clipPath id="${id}"><rect x="${shown(l)}" y="${shown(t)}" width="${shown(w)}" height="${
                shown(h)
              }"/></clipPath>`
            )
            state.clipId = id
          } else {
            const prevAttr = state.clipId === undefined ? "" : ` clip-path="url(#${state.clipId})"`
            const w = Math.max(0, r - l)
            const h = Math.max(0, b - t)
            const id = `c${clipCount++}`
            if (state.clipId === undefined) {
              state.clipRect = [l, t, r, b]
              state.maskMinX = Math.min(state.maskMinX, l)
              state.maskMinY = Math.min(state.maskMinY, t)
              state.maskMaxX = Math.max(state.maskMaxX, r)
              state.maskMaxY = Math.max(state.maskMaxY, b)
            }
            defs.push(
              `<clipPath id="${id}"${prevAttr}><rect x="${shown(l)}" y="${shown(t)}" width="${shown(w)}" height="${
                shown(h)
              }"/></clipPath>`
            )
            state.clipId = id
          }
        }
        break
      case 75: // EMR_EXTSELECTCLIPRGN
        if (rsize >= 16) {
          const cbRgnData = view.getUint32(off + 8, true)
          const iMode = view.getUint32(off + 12, true)
          if (iMode === 5 && cbRgnData === 0) {
            state.clipId = undefined
            state.maskId = undefined
            state.clipRect = undefined
            state.clipOffX = 0
            state.clipOffY = 0
            resetMaskBounds()
          } else if (cbRgnData >= 32 && off + 16 + 32 <= end) {
            const nCount = view.getUint32(off + 24, true)
            const rgnEnd = Math.min(end, off + 16 + cbRgnData)
            const rectDs: Array<string> = []
            const pushRect = (rawL: number, rawT: number, rawR: number, rawB: number) => {
              // MS-EMF §2.3.2.2: EMR_EXTSELECTCLIPRGN region rectangles are already in device units.
              const l = Math.min(rawL, rawR)
              const t = Math.min(rawT, rawB)
              const r = Math.max(rawL, rawR)
              const b = Math.max(rawT, rawB)
              rectDs.push(
                `M${shown(l)} ${shown(t)}L${shown(r)} ${shown(t)}L${shown(r)} ${shown(b)}L${shown(l)} ${shown(b)}Z`
              )
            }
            if (nCount > 0 && off + 48 + nCount * 16 <= rgnEnd) {
              for (let i = 0; i < nCount; i++) {
                const ro = off + 48 + i * 16
                pushRect(
                  view.getInt32(ro, true),
                  view.getInt32(ro + 4, true),
                  view.getInt32(ro + 8, true),
                  view.getInt32(ro + 12, true)
                )
              }
            } else {
              pushRect(
                view.getInt32(off + 32, true),
                view.getInt32(off + 36, true),
                view.getInt32(off + 40, true),
                view.getInt32(off + 44, true)
              )
            }
            applyEmfClip(Arr.join(rectDs, ""), "nonzero", iMode)
          }
        }
        break
      case 15: // EMR_SETPIXELV
        if (rsize >= 20) {
          const px = view.getInt32(off + 8, true)
          const py = view.getInt32(off + 12, true)
          const color = colorRef(view.getUint32(off + 16, true))
          const [dx, dy] = mapPt(state, px, py)
          emit(`<rect x="${shown(dx)}" y="${shown(dy)}" width="1" height="1" fill="${color}" stroke="none"/>`)
        }
        break
      case 81: // EMR_STRETCHDIBITS
        if (rsize >= 80) {
          const dx = view.getInt32(off + 24, true)
          const dy = view.getInt32(off + 28, true)
          const xSrc = view.getInt32(off + 32, true)
          const ySrc = view.getInt32(off + 36, true)
          const cxSrc = view.getInt32(off + 40, true)
          const cySrc = view.getInt32(off + 44, true)
          const offBmi = view.getUint32(off + 48, true)
          const cbBmi = view.getUint32(off + 52, true)
          const offBits = view.getUint32(off + 56, true)
          const cbBits = view.getUint32(off + 60, true)
          const dwRop = view.getUint32(off + 68, true)
          const cxDest = view.getInt32(off + 72, true)
          const cyDest = view.getInt32(off + 76, true)
          const rotated = state.m12 !== 0 || state.m21 !== 0
          const [ox, oy] = mapPt(state, dx, dy)
          const [ux, uy] = mapPt(state, dx + cxDest, dy)
          const [vx, vy] = mapPt(state, dx, dy + cyDest)
          const [x2, y2] = mapPt(state, dx + cxDest, dy + cyDest)
          const emitStretchFill = (fillAttr: string, rgb: number | undefined) => {
            if (rotated) {
              emit(
                `<path${fillAttr} stroke="none" d="M${shown(ox)} ${shown(oy)}L${shown(ux)} ${shown(uy)}L${shown(x2)} ${
                  shown(y2)
                }L${shown(vx)} ${shown(vy)}Z"/>`
              )
            } else {
              const rx1 = Math.min(ox, x2)
              const ry1 = Math.min(oy, y2)
              const rx2 = Math.max(ox, x2)
              const ry2 = Math.max(oy, y2)
              emit(
                `<rect x="${shown(rx1)}" y="${shown(ry1)}" width="${shown(rx2 - rx1)}" height="${
                  shown(ry2 - ry1)
                }"${fillAttr} stroke="none"/>`,
                rgb !== undefined ? { x1: rx1, y1: ry1, x2: rx2, y2: ry2, rgb } : undefined
              )
            }
          }
          const stretchBackdrop = !rotated
            ? resolveBackdropRgb(
              emfBackdrops,
              Math.min(ox, x2),
              Math.min(oy, y2),
              Math.max(ox, x2),
              Math.max(oy, y2),
              "",
              emfClipKey(),
              effectiveClipRect(state)
            )
            : undefined
          const ropFill = ropFillResult(dwRop, state, stretchBackdrop)
          if (ropFill !== undefined) {
            emitStretchFill(ropFill.fillAttr, ropFill.rgb)
          } else if (
            dwRop !== 0x00aa0029 &&
            cbBmi > 0 && cbBits > 0 && off + offBmi + cbBmi <= end && off + offBits + cbBits <= end
          ) {
            const dib = new Uint8Array(cbBmi + cbBits)
            dib.set(bytes.subarray(off + offBmi, off + offBmi + cbBmi), 0)
            dib.set(bytes.subarray(off + offBits, off + offBits + cbBits), cbBmi)
            const href = dibToBmpDataUrl(dib, cbBmi, dwRop === 0x00330008)
            if (href !== undefined) {
              const [biW, biH] = dibDimensions(view, off + offBmi, cbBmi)
              const cropped = biW > 0 && biH > 0 && cxSrc !== 0 && cySrc !== 0 &&
                (xSrc !== 0 || ySrc !== 0 || cxSrc !== biW || cySrc !== biH)
              const needsMatrix = cropped || rotated || ux - ox < 0 || vy - oy < 0
              if (needsMatrix) {
                const mat = `matrix(${shown(ux - ox)} ${shown(uy - oy)} ${shown(vx - ox)} ${shown(vy - oy)} ${
                  shown(ox)
                } ${shown(oy)})`
                if (cropped) {
                  const cid = `c${clipCount++}`
                  defs.push(`<clipPath id="${cid}"><rect x="0" y="0" width="1" height="1"/></clipPath>`)
                  const wSrc = Math.abs(cxSrc)
                  const hSrc = Math.abs(cySrc)
                  const sx = cxSrc > 0 ? biW / wSrc : -biW / wSrc
                  const sy = cySrc > 0 ? biH / hSrc : -biH / hSrc
                  const tx = cxSrc > 0 ? -xSrc / wSrc : (xSrc > 0 ? xSrc : wSrc) / wSrc
                  const ty = cySrc > 0 ? -ySrc / hSrc : (ySrc > 0 ? ySrc : hSrc) / hSrc
                  emit(
                    `<g transform="${mat}" clip-path="url(#${cid})"><image href="${href}" x="0" y="0" width="1" height="1" transform="matrix(${
                      shown(sx, 6)
                    } 0 0 ${shown(sy, 6)} ${shown(tx, 6)} ${shown(ty, 6)})" preserveAspectRatio="none"/></g>`
                  )
                } else {
                  emit(
                    `<image href="${href}" x="0" y="0" width="1" height="1" transform="${mat}" preserveAspectRatio="none"/>`
                  )
                }
              } else {
                emit(
                  `<image href="${href}" x="${shown(ox)}" y="${shown(oy)}" width="${shown(ux - ox)}" height="${
                    shown(vy - oy)
                  }" preserveAspectRatio="none"/>`
                )
              }
            }
          }
        }
        break
      case 76: // EMR_BITBLT
      case 77: // EMR_STRETCHBLT
        if (rsize >= (rtype === 77 ? 108 : 100)) {
          const dx = view.getInt32(off + 24, true)
          const dy = view.getInt32(off + 28, true)
          const cxDest = view.getInt32(off + 32, true)
          const cyDest = view.getInt32(off + 36, true)
          const dwRop = view.getUint32(off + 40, true)
          const xSrc = view.getInt32(off + 44, true)
          const ySrc = view.getInt32(off + 48, true)
          const offBmi = view.getUint32(off + 84, true)
          const cbBmi = view.getUint32(off + 88, true)
          const offBits = view.getUint32(off + 92, true)
          const cbBits = view.getUint32(off + 96, true)
          const rotated = state.m12 !== 0 || state.m21 !== 0
          const [ox, oy] = mapPt(state, dx, dy)
          const [ux, uy] = mapPt(state, dx + cxDest, dy)
          const [vx, vy] = mapPt(state, dx, dy + cyDest)
          const [x2, y2] = mapPt(state, dx + cxDest, dy + cyDest)
          const rx = Math.min(ox, x2)
          const ry = Math.min(oy, y2)
          const rw = Math.abs(x2 - ox)
          const rh = Math.abs(y2 - oy)
          const emitBlitFill = (fillAttr: string, rgb: number | undefined) => {
            if (rotated) {
              emit(
                `<path${fillAttr} stroke="none" d="M${shown(ox)} ${shown(oy)}L${shown(ux)} ${shown(uy)}L${shown(x2)} ${
                  shown(y2)
                }L${shown(vx)} ${shown(vy)}Z"/>`
              )
            } else {
              emit(
                `<rect x="${shown(rx)}" y="${shown(ry)}" width="${shown(rw)}" height="${
                  shown(rh)
                }"${fillAttr} stroke="none"/>`,
                rgb !== undefined ? { x1: rx, y1: ry, x2: rx + rw, y2: ry + rh, rgb } : undefined
              )
            }
          }
          const blitBackdrop = !rotated
            ? resolveBackdropRgb(emfBackdrops, rx, ry, rx + rw, ry + rh, "", emfClipKey(), effectiveClipRect(state))
            : undefined
          const ropFill = ropFillResult(dwRop, state, blitBackdrop)
          if (ropFill !== undefined) {
            emitBlitFill(ropFill.fillAttr, ropFill.rgb)
          } else if (
            dwRop !== 0x00aa0029 &&
            cbBmi > 0 && cbBits > 0 && off + offBmi + cbBmi <= end && off + offBits + cbBits <= end
          ) {
            const dib = new Uint8Array(cbBmi + cbBits)
            dib.set(bytes.subarray(off + offBmi, off + offBmi + cbBmi), 0)
            dib.set(bytes.subarray(off + offBits, off + offBits + cbBits), cbBmi)
            const href = dibToBmpDataUrl(dib, cbBmi, dwRop === 0x00330008)
            if (href !== undefined) {
              const [biW, biH] = dibDimensions(view, off + offBmi, cbBmi)
              const rawSM11 = view.getFloat32(off + 52, true)
              const rawSM12 = view.getFloat32(off + 56, true)
              const rawSM21 = view.getFloat32(off + 60, true)
              const rawSM22 = view.getFloat32(off + 64, true)
              const rawSDx = view.getFloat32(off + 68, true)
              const rawSDy = view.getFloat32(off + 72, true)
              const validSrcXform = Number.isFinite(rawSM11) && Number.isFinite(rawSM12) &&
                Number.isFinite(rawSM21) && Number.isFinite(rawSM22) && Number.isFinite(rawSDx) &&
                Number.isFinite(rawSDy) && (rawSM11 !== 0 || rawSM12 !== 0 || rawSM21 !== 0 || rawSM22 !== 0)
              const sM11 = validSrcXform ? rawSM11 : 1
              const sM12 = validSrcXform ? rawSM12 : 0
              const sM21 = validSrcXform ? rawSM21 : 0
              const sM22 = validSrcXform ? rawSM22 : 1
              const sDx = Number.isFinite(rawSDx) ? rawSDx : 0
              const sDy = Number.isFinite(rawSDy) ? rawSDy : 0
              const rawCxSrc = rtype === 77 ? view.getInt32(off + 100, true) : Math.abs(cxDest)
              const rawCySrc = rtype === 77 ? view.getInt32(off + 104, true) : Math.abs(cyDest)
              const txSrc = xSrc * sM11 + ySrc * sM21 + sDx
              const tySrc = xSrc * sM12 + ySrc * sM22 + sDy
              const cxSrc = rawCxSrc * sM11
              const cySrc = rawCySrc * sM22
              const cropped = biW > 0 && biH > 0 && cxSrc !== 0 && cySrc !== 0 &&
                (txSrc !== 0 || tySrc !== 0 || cxSrc !== biW || cySrc !== biH)
              const needsImgMatrix = cropped || rotated || ux - ox < 0 || vy - oy < 0
              if (needsImgMatrix) {
                const mat = `matrix(${shown(ux - ox)} ${shown(uy - oy)} ${shown(vx - ox)} ${shown(vy - oy)} ${
                  shown(ox)
                } ${shown(oy)})`
                if (cropped) {
                  const cid = `c${clipCount++}`
                  defs.push(`<clipPath id="${cid}"><rect x="0" y="0" width="1" height="1"/></clipPath>`)
                  const wSrc = Math.abs(cxSrc)
                  const hSrc = Math.abs(cySrc)
                  const sx = cxSrc > 0 ? biW / wSrc : -biW / wSrc
                  const sy = cySrc > 0 ? biH / hSrc : -biH / hSrc
                  const tx = cxSrc > 0 ? -txSrc / wSrc : (txSrc > 0 ? txSrc : wSrc) / wSrc
                  const ty = cySrc > 0 ? -tySrc / hSrc : (tySrc > 0 ? tySrc : hSrc) / hSrc
                  emit(
                    `<g transform="${mat}" clip-path="url(#${cid})"><image href="${href}" x="0" y="0" width="1" height="1" transform="matrix(${
                      shown(sx, 6)
                    } 0 0 ${shown(sy, 6)} ${shown(tx, 6)} ${shown(ty, 6)})" preserveAspectRatio="none"/></g>`
                  )
                } else {
                  emit(
                    `<image href="${href}" x="0" y="0" width="1" height="1" transform="${mat}" preserveAspectRatio="none"/>`
                  )
                }
              } else {
                emit(
                  `<image href="${href}" x="${shown(ox)}" y="${shown(oy)}" width="${shown(ux - ox)}" height="${
                    shown(vy - oy)
                  }" preserveAspectRatio="none"/>`
                )
              }
            }
          }
        }
        break
      case 83: // EMR_EXTTEXTOUTA
      case 84: // EMR_EXTTEXTOUTW
        if (rsize >= 76) {
          const rawX = view.getInt32(off + 36, true)
          const rawY = view.getInt32(off + 40, true)
          const useCp = (state.textAlign & 0x01) !== 0
          const rx = useCp ? state.cx : rawX
          const ry = useCp ? state.cy : rawY
          const chars = view.getUint32(off + 44, true)
          const offStr = view.getUint32(off + 48, true)
          const fOptions = view.getUint32(off + 52, true)
          const rl = view.getInt32(off + 56, true)
          const rt = view.getInt32(off + 60, true)
          const rr = view.getInt32(off + 64, true)
          const rb = view.getInt32(off + 68, true)
          const offDx = view.getUint32(off + 72, true)
          const rotated = state.m12 !== 0 || state.m21 !== 0
          if ((fOptions & 0x02) !== 0) {
            if (rotated) {
              const p0 = mapPt(state, rl, rt)
              const p1 = mapPt(state, rr, rt)
              const p2 = mapPt(state, rr, rb)
              const p3 = mapPt(state, rl, rb)
              emit(
                `<path fill="${state.bkColor}" stroke="none" d="M${shown(p0[0])} ${shown(p0[1])}L${shown(p1[0])} ${
                  shown(p1[1])
                }L${shown(p2[0])} ${shown(p2[1])}L${shown(p3[0])} ${shown(p3[1])}Z"/>`
              )
            } else {
              const [x1, y1] = mapPt(state, rl, rt)
              const [x2, y2] = mapPt(state, rr, rb)
              emit(
                `<rect x="${shown(Math.min(x1, x2))}" y="${shown(Math.min(y1, y2))}" width="${
                  shown(Math.abs(x2 - x1))
                }" height="${shown(Math.abs(y2 - y1))}" fill="${state.bkColor}" stroke="none"/>`
              )
            }
          }
          if (chars > 0 && off + offStr < end) {
            const isGlyphIndex = (fOptions & 0x10) !== 0
            const maxChars = rtype === 84
              ? Math.min(chars, Math.floor((end - (off + offStr)) / 2))
              : Math.min(chars, end - (off + offStr))
            const text = isGlyphIndex
              ? ""
              : rtype === 84
              ? readUtf16Le(bytes, off + offStr, maxChars)
              : readNullTerminatedAscii(bytes, off + offStr, maxChars, state.font.charSet)
            let dxRawSum: number | undefined
            let dyRawSum = 0
            let dxLog: Array<number> | undefined
            let dyLog: Array<number> | undefined
            const isPdy = (fOptions & 0x2000) !== 0
            const strideBytes = isPdy ? 8 : 4
            if (offDx > 0 && off + offDx + chars * strideBytes <= end) {
              dxRawSum = 0
              dxLog = []
              if (isPdy) dyLog = []
              const cs = state.font.charSet
              const isDbcs = rtype === 83 && !isGlyphIndex
              for (let i = 0; i < chars;) {
                const span = isDbcs && i + 1 < maxChars && isDbcsLead(cs, bytes[off + offStr + i]!) ? 2 : 1
                let dxi = 0
                let dyi = 0
                for (let k = 0; k < span && i + k < chars; k++) {
                  dxi += view.getInt32(off + offDx + (i + k) * strideBytes, true)
                  if (isPdy) dyi += view.getInt32(off + offDx + (i + k) * strideBytes + 4, true)
                }
                i += span
                dxRawSum += dxi
                dxLog.push(dxi)
                if (isPdy) {
                  dyRawSum += dyi
                  dyLog!.push(dyi)
                }
              }
            }
            if (useCp) {
              const fontSize = Math.abs(state.font.height) || 12
              const advX = dxRawSum ?? Math.round((isGlyphIndex ? chars : text.length) * fontSize * 0.65)
              const advY = dyRawSum
              const rad = -state.font.escapement * Math.PI / 1800
              const cos = Math.cos(rad)
              const sin = Math.sin(rad)
              state.cx += Math.round(advX * cos - advY * sin)
              state.cy += Math.round(advX * sin + advY * cos)
            }
            if (isGlyphIndex) break
            const el = textElement(state, rx, ry, text, minStroke, dxLog, dyLog)
            if (el !== "") {
              if ((fOptions & 0x04) !== 0) {
                const cid = `c${clipCount++}`
                if (rotated) {
                  const p0 = mapPt(state, rl, rt)
                  const p1 = mapPt(state, rr, rt)
                  const p2 = mapPt(state, rr, rb)
                  const p3 = mapPt(state, rl, rb)
                  defs.push(
                    `<clipPath id="${cid}"><path d="M${shown(p0[0])} ${shown(p0[1])}L${shown(p1[0])} ${shown(p1[1])}L${
                      shown(p2[0])
                    } ${shown(p2[1])}L${shown(p3[0])} ${shown(p3[1])}Z"/></clipPath>`
                  )
                } else {
                  const [x1, y1] = mapPt(state, rl, rt)
                  const [x2, y2] = mapPt(state, rr, rb)
                  defs.push(
                    `<clipPath id="${cid}"><rect x="${shown(Math.min(x1, x2))}" y="${shown(Math.min(y1, y2))}" width="${
                      shown(Math.abs(x2 - x1))
                    }" height="${shown(Math.abs(y2 - y1))}"/></clipPath>`
                  )
                }
                emit(`<g clip-path="url(#${cid})">${el}</g>`)
              } else {
                emit(el)
              }
            }
          }
        }
        break
    }

    off += rsize
  }

  if (body.length === 0) return undefined
  let defBlock = defs.length === 0 ? "" : `<defs>${Arr.join(defs, "")}</defs>`
  if (Str.includes("__MX__")(defBlock)) {
    const padX = Math.max(vbW, vbH, 100) * 4 + totalEmfClipOffX * 2
    const padY = Math.max(vbW, vbH, 100) * 4 + totalEmfClipOffY * 2
    const fmx = globalMaskMinX - padX
    const fmy = globalMaskMinY - padY
    const fmw = (globalMaskMaxX - globalMaskMinX) + padX * 2
    const fmh = (globalMaskMaxY - globalMaskMinY) + padY * 2
    defBlock = Str.replace(/__MH__/g, shown(fmh))(
      Str.replace(/__MW__/g, shown(fmw))(
        Str.replace(/__MY__/g, shown(fmy))(
          Str.replace(/__MX__/g, shown(fmx))(defBlock)
        )
      )
    )
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${shown(vbX)} ${shown(vbY)} ${shown(vbW)} ${
    shown(vbH)
  }" width="${shown(widthPt)}" height="${shown(heightPt)}">${defBlock}${Arr.join(body, "")}</svg>`
  return { svg, width: Math.max(1, widthPt), height: Math.max(1, heightPt) }
}

/** Decodes a Windows Metafile (WMF, both Aldus Placeable and standard) into SVG. */
const decodeWmf = (bytes: Uint8Array): DecodedMetafile | undefined => {
  if (bytes.length < 18) return undefined
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)

  let off = 0
  let placeableBox: readonly [number, number, number, number] | undefined
  let unitsPerInch = 1440
  if (bytes.length >= 22 && view.getUint32(0, true) === 0x9ac6cdd7) {
    const left = view.getInt16(6, true)
    const top = view.getInt16(8, true)
    const right = view.getInt16(10, true)
    const bottom = view.getInt16(12, true)
    unitsPerInch = view.getUint16(14, true) || 1440
    placeableBox = [left, top, right, bottom]
    off = 22
  }
  if (off + 18 > bytes.length) return undefined
  const fileType = view.getUint16(off, true)
  const headerSize = view.getUint16(off + 2, true)
  if ((fileType !== 1 && fileType !== 2) || headerSize !== 9) return undefined
  off += 18

  let state = makeState()
  const stack: Array<DcState> = []
  const objects: Array<GdiObject | undefined> = []
  type WmfWin = {
    readonly wx: number
    readonly wy: number
    readonly wex: number
    readonly wey: number
    readonly vx: number
    readonly vy: number
    readonly vex: number
    readonly vey: number
  }
  const defs: Array<string> = []
  const wmfClips: Array<
    | {
      readonly kind: "intersect" | "exclude"
      readonly id: string
      readonly prevId: string | undefined
      readonly l: number
      readonly t: number
      readonly r: number
      readonly b: number
      readonly win: WmfWin | undefined
      readonly org: readonly [number, number]
      readonly vorg: readonly [number, number]
    }
    | {
      readonly kind: "offset"
      readonly id: string
      readonly prevId: string
      readonly dx: number
      readonly dy: number
      readonly win: WmfWin | undefined
    }
  > = []
  const body: Array<
    {
      readonly el: string
      readonly pixel?: { readonly x: number; readonly y: number; readonly color: string }
      readonly win: WmfWin | undefined
      readonly org: readonly [number, number]
      readonly vorg: readonly [number, number]
      readonly clipId: string | undefined
    }
  > = []
  let clipCount = 0
  let lastWin: WmfWin | undefined
  let hasUnwindowedDraw = false
  let hasViewportTransform = false
  let minX = Number.POSITIVE_INFINITY
  let minY = Number.POSITIVE_INFINITY
  let maxX = Number.NEGATIVE_INFINITY
  let maxY = Number.NEGATIVE_INFINITY

  const addObj = (obj: GdiObject) => {
    const idx = Arr.findFirstIndex(objects, (o) => o === undefined)
    if (Option.isSome(idx)) objects[idx.value] = obj
    else objects.push(obj)
  }

  const wmfMap = (x: number, y: number): readonly [number, number] => {
    const dx = state.hasWindowExt && state.hasViewportExt && state.wex !== 0
      ? (x - state.wx) * (state.vex / state.wex) + state.vx
      : x - state.wx + state.vx
    const dy = state.hasWindowExt && state.hasViewportExt && state.wey !== 0
      ? (y - state.wy) * (state.vey / state.wey) + state.vy
      : y - state.wy + state.vy
    if (dx < minX) minX = dx
    if (dy < minY) minY = dy
    if (dx > maxX) maxX = dx
    if (dy > maxY) maxY = dy
    return [x, y]
  }

  const initW = placeableBox !== undefined ? Math.max(1, Math.abs(placeableBox[2] - placeableBox[0])) : 1000
  const initH = placeableBox !== undefined ? Math.max(1, Math.abs(placeableBox[3] - placeableBox[1])) : 1000
  const minStroke = Math.max(initW, initH) / 1000

  const wmfBackdrops: Array<BackdropEntry> = []
  const wmfCoordKey = (): string =>
    state.hasWindowExt
      ? `${state.wx},${state.wy},${state.wex},${state.wey},${state.vx},${state.vy},${state.vex},${state.vey}`
      : `${state.wx},${state.wy},${state.vx},${state.vy}`
  const wmfClipKey = (): string => (state.clipId === undefined || state.clipRect !== undefined ? "" : state.clipId)

  const emit = (el: string, backdrop?: SolidRect | ReadonlyArray<BackdropEntry>) => {
    if (el !== "") {
      const win = state.hasWindowExt && state.wex !== 0 && state.wey !== 0
        ? {
          wx: state.wx,
          wy: state.wy,
          wex: state.wex,
          wey: state.wey,
          vx: state.vx,
          vy: state.vy,
          vex: state.vex,
          vey: state.vey
        }
        : undefined
      if (win !== undefined) lastWin = win
      else hasUnwindowedDraw = true
      body.push({ el, win, org: [state.wx, state.wy], vorg: [state.vx, state.vy], clipId: state.clipId })
      const coordKey = wmfCoordKey()
      const clipKey = wmfClipKey()
      const pushEntry = (entry: BackdropEntry) => {
        const clipped = clipBackdropEntry(entry, state.clipRect, coordKey, clipKey)
        if (clipped !== undefined) wmfBackdrops.push(clipped)
      }
      if (backdrop === undefined) {
        const b = svgElementBounds(el)
        pushEntry(
          b !== undefined
            ? { _tag: "unknown", x1: b.x1, y1: b.y1, x2: b.x2, y2: b.y2, coordKey, clipKey }
            : { _tag: "unknown" }
        )
      } else if ("x1" in backdrop) {
        pushEntry(
          backdrop.rgb !== undefined
            ? {
              _tag: "rect",
              x1: backdrop.x1,
              y1: backdrop.y1,
              x2: backdrop.x2,
              y2: backdrop.y2,
              rgb: backdrop.rgb,
              coordKey,
              clipKey
            }
            : {
              _tag: "unknown",
              x1: backdrop.x1,
              y1: backdrop.y1,
              x2: backdrop.x2,
              y2: backdrop.y2,
              coordKey,
              clipKey
            }
        )
      } else {
        for (const b of backdrop) pushEntry(b)
      }
    }
  }

  let safety = 0
  while (off + 6 <= bytes.length && safety++ < 200_000) {
    const rsizeWords = view.getUint32(off, true)
    const rfunc = view.getUint16(off + 4, true)
    const rsize = rsizeWords * 2
    if (rfunc === 0) break
    if (rsize < 6 || off + rsize > bytes.length) break
    const p = off + 6

    switch (rfunc) {
      case 0x001e: // META_SAVEDC
        stack.push(cloneState(state))
        break
      case 0x0127: // META_RESTOREDC
        if (rsize >= 8) {
          const n = view.getInt16(p, true)
          const idx = n < 0 ? stack.length + n : n - 1
          if (idx >= 0 && idx < stack.length) {
            state = cloneState(stack[idx]!)
            stack.length = idx
          }
        }
        break
      case 0x0102: // META_SETBKMODE
        if (rsize >= 8) state.bkMode = view.getUint16(p, true)
        break
      case 0x0106: // META_SETPOLYFILLMODE
        if (rsize >= 8) state.polyFillMode = view.getUint16(p, true)
        break
      case 0x012e: // META_SETTEXTALIGN
        if (rsize >= 8) state.textAlign = view.getUint16(p, true)
        break
      case 0x0201: // META_SETBKCOLOR
        if (rsize >= 10) state.bkColor = colorRef(view.getUint32(p, true))
        break
      case 0x0209: // META_SETTEXTCOLOR
        if (rsize >= 10) state.textColor = colorRef(view.getUint32(p, true))
        break
      case 0x020b: // META_SETWINDOWORG
        if (rsize >= 10) {
          state.wy = view.getInt16(p, true)
          state.wx = view.getInt16(p + 2, true)
          state.clipRect = undefined
        }
        break
      case 0x020f: // META_OFFSETWINDOWORG
        if (rsize >= 10) {
          state.wy += view.getInt16(p, true)
          state.wx += view.getInt16(p + 2, true)
          state.clipRect = undefined
        }
        break
      case 0x020c: // META_SETWINDOWEXT
        if (rsize >= 10) {
          state.wey = view.getInt16(p, true)
          state.wex = view.getInt16(p + 2, true)
          if (!state.hasViewportExt) {
            state.vey = state.wey
            state.vex = state.wex
          }
          state.hasWindowExt = true
          state.clipRect = undefined
        }
        break
      case 0x020d: // META_SETVIEWPORTORG
        if (rsize >= 10) {
          state.vy = view.getInt16(p, true)
          state.vx = view.getInt16(p + 2, true)
          hasViewportTransform = true
          state.clipRect = undefined
        }
        break
      case 0x0211: // META_OFFSETVIEWPORTORG
        if (rsize >= 10) {
          state.vy += view.getInt16(p, true)
          state.vx += view.getInt16(p + 2, true)
          hasViewportTransform = true
          state.clipRect = undefined
        }
        break
      case 0x020e: // META_SETVIEWPORTEXT
        if (rsize >= 10) {
          state.vey = view.getInt16(p, true)
          state.vex = view.getInt16(p + 2, true)
          state.hasViewportExt = true
          hasViewportTransform = true
          state.clipRect = undefined
        }
        break
      case 0x0412: // META_SCALEVIEWPORTEXT
        if (rsize >= 14) {
          const yd = view.getInt16(p, true)
          const yn = view.getInt16(p + 2, true)
          const xd = view.getInt16(p + 4, true)
          const xn = view.getInt16(p + 6, true)
          if (xd !== 0 && yd !== 0) {
            state.vex = Math.trunc(state.vex * xn / xd)
            state.vey = Math.trunc(state.vey * yn / yd)
            state.hasViewportExt = true
            hasViewportTransform = true
            state.clipRect = undefined
          }
        }
        break
      case 0x0410: // META_SCALEWINDOWEXT
        if (rsize >= 14) {
          const yd = view.getInt16(p, true)
          const yn = view.getInt16(p + 2, true)
          const xd = view.getInt16(p + 4, true)
          const xn = view.getInt16(p + 6, true)
          if (xd !== 0 && yd !== 0) {
            state.wex = Math.trunc(state.wex * xn / xd)
            state.wey = Math.trunc(state.wey * yn / yd)
            if (!state.hasViewportExt) {
              state.vex = state.wex
              state.vey = state.wey
            }
            state.clipRect = undefined
          }
        }
        break
      case 0x012d: // META_SELECTOBJECT
        if (rsize >= 8) {
          const obj = objects[view.getUint16(p, true)]
          if (obj?._tag === "Pen") state.pen = obj
          else if (obj?._tag === "Brush") state.brush = obj
          else if (obj?._tag === "Font") state.font = obj
        }
        break
      case 0x01f0: // META_DELETEOBJECT
        if (rsize >= 8) {
          const idx = view.getUint16(p, true)
          if (idx < objects.length) objects[idx] = undefined
        }
        break
      case 0x02fa: // META_CREATEPENINDIRECT
        if (rsize >= 16) {
          const style = view.getUint16(p, true)
          const width = view.getInt16(p + 2, true)
          const color = colorRef(view.getUint32(p + 6, true))
          addObj({ _tag: "Pen", style, width, color })
        }
        break
      case 0x02fc: // META_CREATEBRUSHINDIRECT
        if (rsize >= 14) {
          const style = view.getUint16(p, true)
          const color = colorRef(view.getUint32(p + 2, true))
          addObj({ _tag: "Brush", style, color })
        }
        break
      case 0x02fb: // META_CREATEFONTINDIRECT
        if (rsize >= 24) {
          const height = view.getInt16(p, true)
          const escapement = view.getInt16(p + 4, true)
          const weight = view.getInt16(p + 8, true)
          const italic = bytes[p + 10] !== 0
          const underline = bytes[p + 11] !== 0
          const strikeout = bytes[p + 12] !== 0
          const charSet = bytes[p + 13]
          const family = readNullTerminatedAscii(bytes, p + 18, Math.min(32, rsize - 24), charSet)
          addObj({
            _tag: "Font",
            height,
            family,
            bold: weight >= 600,
            italic,
            underline,
            strikeout,
            escapement,
            charSet
          })
        }
        break
      case 0x00f7: // META_CREATEPALETTE
      case 0x01f9: // META_CREATEPATTERNBRUSH
      case 0x06ff: // META_CREATEREGION
      case 0x0142: // META_DIBCREATEPATTERNBRUSH
        addObj({ _tag: "Other" })
        break
      case 0x0214: // META_MOVETO
        if (rsize >= 10) {
          state.cy = view.getInt16(p, true)
          state.cx = view.getInt16(p + 2, true)
        }
        break
      case 0x0213: // META_LINETO
        if (rsize >= 10) {
          const ny = view.getInt16(p, true)
          const nx = view.getInt16(p + 2, true)
          const [x1, y1] = wmfMap(state.cx, state.cy)
          const [x2, y2] = wmfMap(nx, ny)
          state.cx = nx
          state.cy = ny
          emit(
            `<path fill="none"${strokeAttrs(state, minStroke)} d="M${shown(x1)} ${shown(y1)}L${shown(x2)} ${
              shown(y2)
            }"/>`
          )
        }
        break
      case 0x0324: // META_POLYGON
      case 0x0325: // META_POLYLINE
        if (rsize >= 8) {
          const count = view.getUint16(p, true)
          const isPoly = rfunc === 0x0324
          const segs: Array<string> = []
          for (let i = 0; i < count && p + 2 + (i + 1) * 4 <= off + rsize; i++) {
            const [px, py] = wmfMap(view.getInt16(p + 2 + i * 4, true), view.getInt16(p + 2 + i * 4 + 2, true))
            segs.push(`${i === 0 ? "M" : "L"}${shown(px)} ${shown(py)}`)
          }
          if (segs.length > 0) {
            if (isPoly) segs.push("Z")
            emit(
              `<path${isPoly ? fillAttrs(state) : ` fill="none"`}${strokeAttrs(state, minStroke)} d="${
                Arr.join(segs, "")
              }"/>`
            )
          }
        }
        break
      case 0x0538: // META_POLYPOLYGON
        if (rsize >= 8) {
          const numPolys = view.getUint16(p, true)
          const countsOff = p + 2
          let cursor = countsOff + numPolys * 2
          const segs: Array<string> = []
          for (let k = 0; k < numPolys && countsOff + (k + 1) * 2 <= off + rsize; k++) {
            const cnt = view.getUint16(countsOff + k * 2, true)
            for (let i = 0; i < cnt && cursor + 4 <= off + rsize; i++) {
              const [px, py] = wmfMap(view.getInt16(cursor, true), view.getInt16(cursor + 2, true))
              cursor += 4
              segs.push(`${i === 0 ? "M" : "L"}${shown(px)} ${shown(py)}`)
            }
            if (cnt > 0) segs.push("Z")
          }
          if (segs.length > 0) {
            emit(`<path${fillAttrs(state)}${strokeAttrs(state, minStroke)} d="${Arr.join(segs, "")}"/>`)
          }
        }
        break
      case 0x0418: // META_ELLIPSE
      case 0x041b: // META_RECTANGLE
      case 0x061c: // META_ROUNDRECT
        if (rsize >= 14) {
          const isRound = rfunc === 0x061c && rsize >= 18
          const base = isRound ? p + 4 : p
          const ry = isRound ? Math.abs(view.getInt16(p, true)) / 2 : 0
          const rx = isRound ? Math.abs(view.getInt16(p + 2, true)) / 2 : 0
          const b = view.getInt16(base, true)
          const r = view.getInt16(base + 2, true)
          const t = view.getInt16(base + 4, true)
          const l = view.getInt16(base + 6, true)
          const [x1, y1] = wmfMap(l, t)
          const [x2, y2] = wmfMap(r, b)
          const lx = Math.min(x1, x2)
          const ly = Math.min(y1, y2)
          const lw = Math.abs(x2 - x1)
          const lh = Math.abs(y2 - y1)
          if (rfunc === 0x0418) {
            const halfSw = strokeWidthOf(state, minStroke) / 2
            emit(
              `<ellipse cx="${shown(lx + lw / 2)}" cy="${shown(ly + lh / 2)}" rx="${shown(lw / 2)}" ry="${
                shown(lh / 2)
              }"${fillAttrs(state)}${strokeAttrs(state, minStroke)}/>`,
              { x1: lx - halfSw, y1: ly - halfSw, x2: lx + lw + halfSw, y2: ly + lh + halfSw }
            )
          } else {
            const round = rx > 0 || ry > 0 ? ` rx="${shown(rx)}" ry="${shown(ry)}"` : ""
            const sw = strokeWidthOf(state, minStroke)
            const backdrop = rx === 0 && ry === 0
              ? rectBackdropEntries(lx, ly, lw, lh, sw, state, wmfCoordKey(), wmfClipKey())
              : { x1: lx - sw / 2, y1: ly - sw / 2, x2: lx + lw + sw / 2, y2: ly + lh + sw / 2 }
            emit(
              `<rect x="${shown(lx)}" y="${shown(ly)}" width="${shown(lw)}" height="${shown(lh)}"${round}${
                fillAttrs(state)
              }${strokeAttrs(state, minStroke)}/>`,
              backdrop
            )
          }
        }
        break
      case 0x0817: // META_ARC
      case 0x081a: // META_PIE
      case 0x0830: // META_CHORD
        if (rsize >= 22) {
          const ey = view.getInt16(p, true)
          const ex = view.getInt16(p + 2, true)
          const sy = view.getInt16(p + 4, true)
          const sx = view.getInt16(p + 6, true)
          const b = view.getInt16(p + 8, true)
          const r = view.getInt16(p + 10, true)
          const t = view.getInt16(p + 12, true)
          const l = view.getInt16(p + 14, true)
          wmfMap(l, t)
          wmfMap(r, b)
          const mode = rfunc === 0x081a ? "pie" : rfunc === 0x0830 ? "chord" : "arc"
          const d = arcPathD((l + r) / 2, (t + b) / 2, Math.abs(r - l) / 2, Math.abs(b - t) / 2, sx, sy, ex, ey, mode)
          emit(`<path${mode === "arc" ? ` fill="none"` : fillAttrs(state)}${strokeAttrs(state, minStroke)} d="${d}"/>`)
        }
        break
      case 0x0415: // META_EXCLUDECLIPRECT
      case 0x0416: // META_INTERSECTCLIPRECT
        if (rsize >= 14) {
          const isExclude = rfunc === 0x0415
          const b0 = view.getInt16(p, true)
          const r0 = view.getInt16(p + 2, true)
          const t0 = view.getInt16(p + 4, true)
          const l0 = view.getInt16(p + 6, true)
          const l = Math.min(l0, r0)
          const t = Math.min(t0, b0)
          const r = Math.max(l0, r0)
          const b = Math.max(t0, b0)
          const win = state.hasWindowExt && state.wex !== 0 && state.wey !== 0
            ? {
              wx: state.wx,
              wy: state.wy,
              wex: state.wex,
              wey: state.wey,
              vx: state.vx,
              vy: state.vy,
              vex: state.vex,
              vey: state.vey
            }
            : undefined
          const id = `c${clipCount++}`
          wmfClips.push({
            kind: isExclude ? "exclude" : "intersect",
            id,
            prevId: state.clipId,
            l,
            t,
            r,
            b,
            win,
            org: [state.wx, state.wy],
            vorg: [state.vx, state.vy]
          })
          state.clipId = id
          if (isExclude) {
            state.clipRect = undefined
          } else if (state.clipRect === undefined) {
            state.clipRect = [l, t, r, b]
          } else {
            const il = Math.max(state.clipRect[0], l)
            const it = Math.max(state.clipRect[1], t)
            const minR = Math.min(state.clipRect[2], r)
            const minB = Math.min(state.clipRect[3], b)
            state.clipRect = [il, it, minR < il ? il : minR, minB < it ? it : minB]
          }
        }
        break
      case 0x0220: // META_OFFSETCLIPRGN
        if (rsize >= 10 && state.clipId !== undefined) {
          const dy = view.getInt16(p, true)
          const dx = view.getInt16(p + 2, true)
          if (dx !== 0 || dy !== 0) {
            if (state.clipRect !== undefined) {
              state.clipRect = [
                state.clipRect[0] + dx,
                state.clipRect[1] + dy,
                state.clipRect[2] + dx,
                state.clipRect[3] + dy
              ]
            }
            const win = state.hasWindowExt && state.wex !== 0 && state.wey !== 0
              ? {
                wx: state.wx,
                wy: state.wy,
                wex: state.wex,
                wey: state.wey,
                vx: state.vx,
                vy: state.vy,
                vex: state.vex,
                vey: state.vey
              }
              : undefined
            const id = `c${clipCount++}`
            wmfClips.push({ kind: "offset", id, prevId: state.clipId, dx, dy, win })
            state.clipId = id
          }
        }
        break
      case 0x061d: // META_PATBLT
        if (rsize >= 18) {
          const dwRop = view.getUint32(p, true)
          if (dwRop !== 0x00aa0029) {
            const h = view.getInt16(p + 4, true)
            const w = view.getInt16(p + 6, true)
            const y = view.getInt16(p + 8, true)
            const x = view.getInt16(p + 10, true)
            wmfMap(x, y)
            wmfMap(x + w, y + h)
            const rx1 = Math.min(x, x + w)
            const ry1 = Math.min(y, y + h)
            const rx2 = Math.max(x, x + w)
            const ry2 = Math.max(y, y + h)
            const backdrop = resolveBackdropRgb(
              wmfBackdrops,
              rx1,
              ry1,
              rx2,
              ry2,
              wmfCoordKey(),
              wmfClipKey(),
              state.clipRect
            )
            const res = ropFillResult(dwRop, state, backdrop) ?? {
              fillAttr: fillAttrs(state),
              rgb: state.brush.style === 1 ? undefined : parseHexRgb(state.brush.color)
            }
            emit(
              `<rect x="${shown(rx1)}" y="${shown(ry1)}" width="${shown(rx2 - rx1)}" height="${
                shown(ry2 - ry1)
              }"${res.fillAttr} stroke="none"/>`,
              res.rgb !== undefined ? { x1: rx1, y1: ry1, x2: rx2, y2: ry2, rgb: res.rgb } : undefined
            )
          }
        }
        break
      case 0x041f: // META_SETPIXEL
        if (rsize >= 14) {
          const color = colorRef(view.getUint32(p, true))
          const py = view.getInt16(p + 4, true)
          const px = view.getInt16(p + 6, true)
          const sx = state.hasWindowExt && state.hasViewportExt && state.wex !== 0 && state.vex !== 0
            ? state.vex / state.wex
            : 1
          const sy = state.hasWindowExt && state.hasViewportExt && state.wey !== 0 && state.vey !== 0
            ? state.vey / state.wey
            : 1
          const pw = Math.abs(1 / sx)
          const ph = Math.abs(1 / sy)
          wmfMap(px, py)
          wmfMap(px + (sx < 0 ? -pw : pw), py + (sy < 0 ? -ph : ph))
          const win = state.hasWindowExt && state.wex !== 0 && state.wey !== 0
            ? {
              wx: state.wx,
              wy: state.wy,
              wex: state.wex,
              wey: state.wey,
              vx: state.vx,
              vy: state.vy,
              vex: state.vex,
              vey: state.vey
            }
            : undefined
          if (win !== undefined) lastWin = win
          else hasUnwindowedDraw = true
          body.push({
            el: "",
            pixel: { x: px, y: py, color },
            win,
            org: [state.wx, state.wy],
            vorg: [state.vx, state.vy],
            clipId: state.clipId
          })
          wmfBackdrops.push({ _tag: "unknown" })
        }
        break
      case 0x0521: // META_TEXTOUT
        if (rsize >= 12) {
          const len = view.getUint16(p, true)
          const padded = len + (len % 2)
          if (p + 2 + padded + 4 <= off + rsize) {
            const text = readNullTerminatedAscii(bytes, p + 2, len, state.font.charSet)
            const rawY = view.getInt16(p + 2 + padded, true)
            const rawX = view.getInt16(p + 2 + padded + 2, true)
            const useCp = (state.textAlign & 0x01) !== 0
            const x = useCp ? state.cx : rawX
            const y = useCp ? state.cy : rawY
            const fontSize = Math.abs(state.font.height) || 12
            const adv = Math.max(fontSize * 0.6, text.length * fontSize * 0.65)
            const hAlign = state.textAlign & 0x06
            const vAlign = state.textAlign & 0x18
            const x0 = hAlign === 0x06 ? x - adv / 2 : hAlign === 0x02 ? x - adv : x
            const y0 = vAlign === 0x18 ? y - fontSize : vAlign === 0x08 ? y - fontSize * 1.2 : y
            const rad = -state.font.escapement * Math.PI / 1800
            const cos = Math.cos(rad)
            const sin = Math.sin(rad)
            for (
              const [cx0, cy0] of [
                [x0, y0],
                [x0 + adv, y0],
                [x0 + adv, y0 + fontSize * 1.2],
                [x0, y0 + fontSize * 1.2]
              ] as const
            ) {
              const rx = x + (cx0 - x) * cos - (cy0 - y) * sin
              const ry = y + (cx0 - x) * sin + (cy0 - y) * cos
              wmfMap(rx, ry)
            }
            if (useCp) {
              state.cx += Math.round(adv * cos)
              state.cy += Math.round(adv * sin)
            }
            emit(
              textElement(
                { ...state, wx: 0, wy: 0, wex: 1, wey: 1, vx: 0, vy: 0, vex: 1, vey: 1 },
                x,
                y,
                text,
                minStroke
              )
            )
          }
        }
        break
      case 0x0a32: // META_EXTTEXTOUT
        if (rsize >= 14) {
          const rawY = view.getInt16(p, true)
          const rawX = view.getInt16(p + 2, true)
          const useCp = (state.textAlign & 0x01) !== 0
          const x = useCp ? state.cx : rawX
          const y = useCp ? state.cy : rawY
          const len = view.getUint16(p + 4, true)
          const fwOpts = view.getUint16(p + 6, true)
          const hasRect = (fwOpts & 0x06) !== 0
          let clipRect: readonly [number, number, number, number] | undefined
          if (hasRect && rsize >= 22) {
            const rl = view.getInt16(p + 8, true)
            const rt = view.getInt16(p + 10, true)
            const rr = view.getInt16(p + 12, true)
            const rb = view.getInt16(p + 14, true)
            if ((fwOpts & 0x04) !== 0) {
              clipRect = [Math.min(rl, rr), Math.min(rt, rb), Math.max(rl, rr), Math.max(rt, rb)]
            }
            if ((fwOpts & 0x02) !== 0) {
              wmfMap(rl, rt)
              wmfMap(rr, rb)
              emit(
                `<rect x="${shown(Math.min(rl, rr))}" y="${shown(Math.min(rt, rb))}" width="${
                  shown(Math.abs(rr - rl))
                }" height="${shown(Math.abs(rb - rt))}" fill="${state.bkColor}" stroke="none"/>`
              )
            }
          }
          const strOff = p + 8 + (hasRect ? 8 : 0)
          if (len > 0 && strOff + len <= off + rsize) {
            const text = readNullTerminatedAscii(bytes, strOff, len, state.font.charSet)
            const fontSize = Math.abs(state.font.height) || 12
            const dxOff = strOff + len + (len % 2)
            let dxSum: number | undefined
            let dxArr: Array<number> | undefined
            if (dxOff + len * 2 <= off + rsize) {
              let sum = 0
              dxArr = []
              for (let i = 0; i < len;) {
                const span = i + 1 < len && isDbcsLead(state.font.charSet, bytes[strOff + i]!) ? 2 : 1
                let dxi = 0
                for (let k = 0; k < span && i + k < len; k++) dxi += view.getInt16(dxOff + (i + k) * 2, true)
                i += span
                sum += dxi
                dxArr.push(dxi)
              }
              dxSum = sum
            }
            const adv = dxSum !== undefined ? dxSum : Math.max(fontSize * 0.6, text.length * fontSize * 0.65)
            const hAlign = state.textAlign & 0x06
            const vAlign = state.textAlign & 0x18
            const x0 = hAlign === 0x06 ? x - adv / 2 : hAlign === 0x02 ? x - adv : x
            const y0 = vAlign === 0x18 ? y - fontSize : vAlign === 0x08 ? y - fontSize * 1.2 : y
            const rad = -state.font.escapement * Math.PI / 1800
            const cos = Math.cos(rad)
            const sin = Math.sin(rad)
            if (clipRect !== undefined) {
              wmfMap(clipRect[0], clipRect[1])
              wmfMap(clipRect[2], clipRect[3])
            } else {
              for (
                const [cx0, cy0] of [
                  [x0, y0],
                  [x0 + adv, y0],
                  [x0 + adv, y0 + fontSize * 1.2],
                  [x0, y0 + fontSize * 1.2]
                ] as const
              ) {
                const rx = x + (cx0 - x) * cos - (cy0 - y) * sin
                const ry = y + (cx0 - x) * sin + (cy0 - y) * cos
                wmfMap(rx, ry)
              }
            }
            if (useCp) {
              state.cx += Math.round(adv * cos)
              state.cy += Math.round(adv * sin)
            }
            const el = textElement(
              { ...state, wx: 0, wy: 0, wex: 1, wey: 1, vx: 0, vy: 0, vex: 1, vey: 1 },
              x,
              y,
              text,
              minStroke,
              dxArr
            )
            if (el !== "") {
              if (clipRect !== undefined) {
                const win = state.hasWindowExt && state.wex !== 0 && state.wey !== 0
                  ? {
                    wx: state.wx,
                    wy: state.wy,
                    wex: state.wex,
                    wey: state.wey,
                    vx: state.vx,
                    vy: state.vy,
                    vex: state.vex,
                    vey: state.vey
                  }
                  : undefined
                const cid = `c${clipCount++}`
                wmfClips.push({
                  kind: "intersect",
                  id: cid,
                  prevId: state.clipId,
                  l: clipRect[0],
                  t: clipRect[1],
                  r: clipRect[2],
                  b: clipRect[3],
                  win,
                  org: [state.wx, state.wy],
                  vorg: [state.vx, state.vy]
                })
                if (win !== undefined) lastWin = win
                else hasUnwindowedDraw = true
                body.push({ el, win, org: [state.wx, state.wy], vorg: [state.vx, state.vy], clipId: cid })
              } else {
                emit(el)
              }
            }
          }
        }
        break
      case 0x0f43: // META_STRETCHDIB
      case 0x0b41: // META_DIBSTRETCHBLT
      case 0x0940: // META_DIBBITBLT
        if (rsize >= (rfunc === 0x0940 ? 24 : 28)) {
          const isStretchDib = rfunc === 0x0f43
          const isBitBlt = rfunc === 0x0940
          const noBitmap = isBitBlt ? rsize === 24 : !isStretchDib && rsize === 28
          const dwRop = view.getUint32(p, true)
          const base = isStretchDib ? p + 6 : p + 4
          let cySrc: number
          let cxSrc: number
          let ySrc: number
          let xSrc: number
          let dh: number
          let dw: number
          let dy: number
          let dx: number
          let dibOff: number
          if (isBitBlt) {
            ySrc = view.getInt16(base, true)
            xSrc = view.getInt16(base + 2, true)
            const destBase = noBitmap ? base + 6 : base + 4
            dh = view.getInt16(destBase, true)
            dw = view.getInt16(destBase + 2, true)
            dy = view.getInt16(destBase + 4, true)
            dx = view.getInt16(destBase + 6, true)
            cySrc = dh
            cxSrc = dw
            dibOff = noBitmap ? off + rsize : base + 12
          } else {
            cySrc = view.getInt16(base, true)
            cxSrc = view.getInt16(base + 2, true)
            ySrc = view.getInt16(base + 4, true)
            xSrc = view.getInt16(base + 6, true)
            const destBase = noBitmap ? base + 10 : base + 8
            dh = view.getInt16(destBase, true)
            dw = view.getInt16(destBase + 2, true)
            dy = view.getInt16(destBase + 4, true)
            dx = view.getInt16(destBase + 6, true)
            dibOff = noBitmap ? off + rsize : base + 16
          }
          const rx1 = Math.min(dx, dx + dw)
          const ry1 = Math.min(dy, dy + dh)
          const rx2 = Math.max(dx, dx + dw)
          const ry2 = Math.max(dy, dy + dh)
          const wmfBackdrop = resolveBackdropRgb(
            wmfBackdrops,
            rx1,
            ry1,
            rx2,
            ry2,
            wmfCoordKey(),
            wmfClipKey(),
            state.clipRect
          )
          const ropFill = ropFillResult(dwRop, state, wmfBackdrop)
          if (ropFill !== undefined) {
            wmfMap(dx, dy)
            wmfMap(dx + dw, dy + dh)
            emit(
              `<rect x="${shown(rx1)}" y="${shown(ry1)}" width="${shown(rx2 - rx1)}" height="${
                shown(ry2 - ry1)
              }"${ropFill.fillAttr} stroke="none"/>`,
              ropFill.rgb !== undefined ? { x1: rx1, y1: ry1, x2: rx2, y2: ry2, rgb: ropFill.rgb } : undefined
            )
          } else if (dwRop !== 0x00aa0029 && dibOff < off + rsize) {
            const href = dibToBmpDataUrl(bytes.subarray(dibOff, off + rsize), undefined, dwRop === 0x00330008)
            if (href !== undefined) {
              wmfMap(dx, dy)
              wmfMap(dx + dw, dy + dh)
              const [biW, biH] = dibDimensions(view, dibOff, off + rsize - dibOff)
              const cropped = biW > 0 && biH > 0 && cxSrc !== 0 && cySrc !== 0 &&
                (xSrc !== 0 || ySrc !== 0 || cxSrc !== biW || cySrc !== biH)
              if (cropped || dw < 0 || dh < 0) {
                const mat = `matrix(${shown(dw)} 0 0 ${shown(dh)} ${shown(dx)} ${shown(dy)})`
                if (cropped) {
                  const cid = `c${clipCount++}`
                  defs.push(`<clipPath id="${cid}"><rect x="0" y="0" width="1" height="1"/></clipPath>`)
                  const wSrc = Math.abs(cxSrc)
                  const hSrc = Math.abs(cySrc)
                  const sx = cxSrc > 0 ? biW / wSrc : -biW / wSrc
                  const sy = cySrc > 0 ? biH / hSrc : -biH / hSrc
                  const tx = cxSrc > 0 ? -xSrc / wSrc : (xSrc > 0 ? xSrc : wSrc) / wSrc
                  const ty = cySrc > 0 ? -ySrc / hSrc : (ySrc > 0 ? ySrc : hSrc) / hSrc
                  emit(
                    `<g transform="${mat}" clip-path="url(#${cid})"><image href="${href}" x="0" y="0" width="1" height="1" transform="matrix(${
                      shown(sx, 6)
                    } 0 0 ${shown(sy, 6)} ${shown(tx, 6)} ${shown(ty, 6)})" preserveAspectRatio="none"/></g>`
                  )
                } else {
                  emit(
                    `<image href="${href}" x="0" y="0" width="1" height="1" transform="${mat}" preserveAspectRatio="none"/>`
                  )
                }
              } else {
                emit(
                  `<image href="${href}" x="${shown(dx)}" y="${shown(dy)}" width="${shown(dw)}" height="${
                    shown(dh)
                  }" preserveAspectRatio="none"/>`
                )
              }
            }
          }
        }
        break
    }

    off += rsize
  }

  let vbX = 0
  let vbY = 0
  let vbW = 100
  let vbH = 100
  const win = hasUnwindowedDraw ? undefined : lastWin
  if (win !== undefined) {
    if (hasViewportTransform) {
      vbX = 0
      vbY = 0
      vbW = Math.max(1, Math.abs(win.vex))
      vbH = Math.max(1, Math.abs(win.vey))
    } else {
      vbX = win.wex > 0 ? win.wx : win.wx + win.wex
      vbY = win.wey > 0 ? win.wy : win.wy + win.wey
      vbW = Math.abs(win.wex)
      vbH = Math.abs(win.wey)
    }
  } else if (placeableBox !== undefined) {
    vbX = Math.min(placeableBox[0], placeableBox[2])
    vbY = Math.min(placeableBox[1], placeableBox[3])
    vbW = Math.max(1, Math.abs(placeableBox[2] - placeableBox[0]))
    vbH = Math.max(1, Math.abs(placeableBox[3] - placeableBox[1]))
  } else if (Number.isFinite(minX) && Number.isFinite(maxX) && maxX >= minX && maxY >= minY) {
    const rawW = maxX - minX
    const rawH = maxY - minY
    const pad = Math.max(1, Math.max(rawW, rawH) * 0.05)
    vbX = rawW > 0 ? minX : minX - pad
    vbY = rawH > 0 ? minY : minY - pad
    vbW = rawW > 0 ? rawW : pad * 2
    vbH = rawH > 0 ? rawH : pad * 2
  }

  const widthPt = placeableBox !== undefined
    ? Num.clamp(Math.abs(placeableBox[2] - placeableBox[0]) * 72 / unitsPerInch, { minimum: 1, maximum: 10_000 })
    : Math.max(1, vbW * 0.75)
  const heightPt = placeableBox !== undefined
    ? Num.clamp(Math.abs(placeableBox[3] - placeableBox[1]) * 72 / unitsPerInch, { minimum: 1, maximum: 10_000 })
    : Math.max(1, vbH * 0.75)

  if (body.length === 0) return undefined
  const resolvedWmfClips = new Map<string, readonly [number, number, number, number]>()
  const wmfMaskIds = new Set<string>()
  const useUnitScale = !hasViewportTransform && hasUnwindowedDraw
  const wmfWinScale = (w: WmfWin): readonly [sx: number, sy: number, tx: number, ty: number] => {
    const sx = hasViewportTransform ? w.vex / w.wex : useUnitScale ? 1 : vbW / w.wex
    const sy = hasViewportTransform ? w.vey / w.wey : useUnitScale ? 1 : vbH / w.wey
    const tx = hasViewportTransform ? w.vx - w.wx * sx : useUnitScale ? w.vx - w.wx : vbX - w.wx * sx
    const ty = hasViewportTransform ? w.vy - w.wy * sy : useUnitScale ? w.vy - w.wy : vbY - w.wy * sy
    return [sx, sy, tx, ty]
  }
  let totalOffX = 0
  let totalOffY = 0
  for (const clip of wmfClips) {
    if (clip.kind === "offset") {
      const [sx, sy] = clip.win !== undefined ? wmfWinScale(clip.win) : [1, 1]
      totalOffX += Math.abs(clip.dx * sx)
      totalOffY += Math.abs(clip.dy * sy)
    }
  }
  const maskPadX = Math.max(vbW, vbH, 100) * 4 + totalOffX * 2
  const maskPadY = Math.max(vbW, vbH, 100) * 4 + totalOffY * 2
  const mX = vbX - maskPadX
  const mY = vbY - maskPadY
  const mW = vbW + maskPadX * 2
  const mH = vbH + maskPadY * 2
  const fmtCoord = (v: number): string => v === 0 ? "0" : String(Number(v.toPrecision(12)))
  const fmtScale = fmtCoord
  const mapWmfClipRect = (
    l: number,
    t: number,
    r: number,
    b: number,
    win: WmfWin | undefined,
    org: readonly [number, number],
    vorg: readonly [number, number]
  ): readonly [number, number, number, number] => {
    let cl = l
    let ct = t
    let cr = r
    let cb = b
    if (win !== undefined) {
      const [sx, sy, tx, ty] = wmfWinScale(win)
      const x1 = cl * sx + tx
      const x2 = cr * sx + tx
      const y1 = ct * sy + ty
      const y2 = cb * sy + ty
      cl = Math.min(x1, x2)
      cr = Math.max(x1, x2)
      ct = Math.min(y1, y2)
      cb = Math.max(y1, y2)
    } else if (org[0] !== 0 || org[1] !== 0 || vorg[0] !== 0 || vorg[1] !== 0) {
      cl += vorg[0] - org[0]
      cr += vorg[0] - org[0]
      ct += vorg[1] - org[1]
      cb += vorg[1] - org[1]
    }
    return [cl, ct, cr, cb]
  }
  for (const clip of wmfClips) {
    const prevIsMask = clip.prevId !== undefined && wmfMaskIds.has(clip.prevId)
    if (clip.kind === "exclude" || prevIsMask) {
      wmfMaskIds.add(clip.id)
      const maskHdr = `<mask id="${clip.id}" maskUnits="userSpaceOnUse" x="${fmtCoord(mX)}" y="${
        fmtCoord(mY)
      }" width="${fmtCoord(mW)}" height="${fmtCoord(mH)}">`
      if (clip.kind === "exclude") {
        const [el, et, er, eb] = mapWmfClipRect(clip.l, clip.t, clip.r, clip.b, clip.win, clip.org, clip.vorg)
        const baseRect = `<rect x="${fmtCoord(mX)}" y="${fmtCoord(mY)}" width="${fmtCoord(mW)}" height="${
          fmtCoord(mH)
        }" fill="#ffffff"/>`
        const base = clip.prevId === undefined
          ? baseRect
          : prevIsMask
          ? `<g mask="url(#${clip.prevId})">${baseRect}</g>`
          : `<g clip-path="url(#${clip.prevId})">${baseRect}</g>`
        defs.push(
          `${maskHdr}${base}<rect x="${fmtCoord(el)}" y="${fmtCoord(et)}" width="${
            fmtCoord(Math.max(0, er - el))
          }" height="${fmtCoord(Math.max(0, eb - et))}" fill="#000000"/></mask>`
        )
      } else if (clip.kind === "offset") {
        const [sx, sy] = clip.win !== undefined ? wmfWinScale(clip.win) : [1, 1]
        defs.push(
          `${maskHdr}<g transform="translate(${fmtCoord(clip.dx * sx)} ${fmtCoord(clip.dy * sy)})"><rect x="${
            fmtCoord(mX)
          }" y="${fmtCoord(mY)}" width="${fmtCoord(mW)}" height="${
            fmtCoord(mH)
          }" fill="#ffffff" mask="url(#${clip.prevId})"/></g></mask>`
        )
      } else {
        const [cl, ct, cr, cb] = mapWmfClipRect(clip.l, clip.t, clip.r, clip.b, clip.win, clip.org, clip.vorg)
        defs.push(
          `${maskHdr}<rect x="${fmtCoord(cl)}" y="${fmtCoord(ct)}" width="${fmtCoord(Math.max(0, cr - cl))}" height="${
            fmtCoord(Math.max(0, cb - ct))
          }" fill="#ffffff" mask="url(#${clip.prevId})"/></mask>`
        )
      }
      continue
    }
    let cl: number
    let ct: number
    let cr: number
    let cb: number
    if (clip.kind === "offset") {
      const prev = resolvedWmfClips.get(clip.prevId)
      if (prev === undefined) continue
      const [sx, sy] = clip.win !== undefined ? wmfWinScale(clip.win) : [1, 1]
      cl = prev[0] + clip.dx * sx
      ct = prev[1] + clip.dy * sy
      cr = prev[2] + clip.dx * sx
      cb = prev[3] + clip.dy * sy
    } else {
      ;[cl, ct, cr, cb] = mapWmfClipRect(clip.l, clip.t, clip.r, clip.b, clip.win, clip.org, clip.vorg)
      if (clip.prevId !== undefined) {
        const prev = resolvedWmfClips.get(clip.prevId)
        if (prev !== undefined) {
          cl = Math.max(cl, prev[0])
          ct = Math.max(ct, prev[1])
          const minR = Math.min(cr, prev[2])
          const minB = Math.min(cb, prev[3])
          cr = minR < cl ? cl : minR
          cb = minB < ct ? ct : minB
        }
      }
    }
    resolvedWmfClips.set(clip.id, [cl, ct, cr, cb])
    defs.push(
      `<clipPath id="${clip.id}"><rect x="${fmtCoord(cl)}" y="${fmtCoord(ct)}" width="${
        fmtCoord(Math.max(0, cr - cl))
      }" height="${fmtCoord(Math.max(0, cb - ct))}"/></clipPath>`
    )
  }
  const defBlock = defs.length === 0 ? "" : `<defs>${Arr.join(defs, "")}</defs>`
  const content = Arr.join(
    Arr.map(body, ({ clipId, el, org, pixel, vorg, win: itemWin }) => {
      let drawn = el
      if (pixel !== undefined) {
        const [sx, sy, tx, ty] = itemWin !== undefined
          ? wmfWinScale(itemWin)
          : [1, 1, vorg[0] - org[0], vorg[1] - org[1]]
        const dx = pixel.x * sx + tx
        const dy = pixel.y * sy + ty
        drawn = `<rect x="${fmtCoord(dx)}" y="${
          fmtCoord(dy)
        }" width="1" height="1" fill="${pixel.color}" stroke="none"/>`
      } else if (itemWin !== undefined) {
        const [sx, sy, tx, ty] = wmfWinScale(itemWin)
        if (!(Math.abs(sx - 1) < 1e-6 && Math.abs(sy - 1) < 1e-6 && Math.abs(tx) < 1e-6 && Math.abs(ty) < 1e-6)) {
          drawn = `<g transform="translate(${fmtCoord(tx)} ${fmtCoord(ty)}) scale(${fmtScale(sx)} ${
            fmtScale(sy)
          })">${drawn}</g>`
        }
      } else if (org[0] !== 0 || org[1] !== 0 || vorg[0] !== 0 || vorg[1] !== 0) {
        drawn = `<g transform="translate(${fmtCoord(vorg[0] - org[0])} ${fmtCoord(vorg[1] - org[1])})">${drawn}</g>`
      }
      return clipId !== undefined && wmfMaskIds.has(clipId)
        ? wrapClip(drawn, undefined, clipId)
        : wrapClip(drawn, clipId)
    }),
    ""
  )
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${fmtCoord(vbX)} ${fmtCoord(vbY)} ${fmtCoord(vbW)} ${
    fmtCoord(vbH)
  }" width="${shown(widthPt)}" height="${shown(heightPt)}">${defBlock}${content}</svg>`
  return { svg, width: widthPt, height: heightPt }
}

/** Decodes an EMF or WMF metafile buffer into an SVG document, or `undefined` if not a metafile. */
export const decodeMetafile = (bytes: Uint8Array, path: string): DecodedMetafile | undefined => {
  if (
    /\.emf$/i.test(path) ||
    (bytes.length >= 44 && bytes[40] === 0x20 && bytes[41] === 0x45 && bytes[42] === 0x4d && bytes[43] === 0x46)
  ) {
    return decodeEmf(bytes)
  }
  if (
    /\.wmf$/i.test(path) ||
    (bytes.length >= 4 && bytes[0] === 0xd7 && bytes[1] === 0xcd && bytes[2] === 0xc6 && bytes[3] === 0x9a)
  ) {
    return decodeWmf(bytes)
  }
  return undefined
}
