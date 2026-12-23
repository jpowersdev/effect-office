/**
 * Draws annotations and form fields that a file leaves to the viewer to draw.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import {
  decodePdfString,
  isArray,
  isDict,
  isName,
  isString,
  pdfArray,
  type PdfDict,
  pdfDict,
  pdfName,
  type PdfStream,
  pdfStream,
  type PdfValue
} from "../pdfObjects.ts"
import { type Font, type Loader, loadFont, tokenizeStream } from "../pdfText.ts"
import { binaryStringToBytes } from "../text.ts"
import { numbersIn } from "./functions.ts"
import { clamp } from "./geometry.ts"

interface FormSettings {
  /** The document's interactive form, which holds what fields share. */
  readonly form: PdfDict | undefined
}

/** A number as content streams write it. */
const n = (value: number): string => String(Num.round(value, 3))

const colorOperator = (values: ReadonlyArray<number>, stroke: boolean): string => {
  const operator = values.length === 1 ? "g" : values.length === 3 ? "rg" : values.length === 4 ? "k" : undefined
  if (operator === undefined) return ""
  return `${Arr.join(Arr.map(values, n), " ")} ${stroke ? Str.toUpperCase(operator) : operator}\n`
}

const line = (points: ReadonlyArray<number>): string => {
  let out = ""
  for (let i = 0; i + 1 < points.length; i += 2) out += `${n(points[i]!)} ${n(points[i + 1]!)} ${i === 0 ? "m" : "l"} `
  return out
}

const ellipse = (x: number, y: number, rx: number, ry: number): string => {
  const kx = rx * 0.5523
  const ky = ry * 0.5523
  const curve = (...points: ReadonlyArray<number>) => `${Arr.join(Arr.map(points, n), " ")} c `
  return `${n(x + rx)} ${n(y)} m ` +
    curve(x + rx, y + ky, x + kx, y + ry, x, y + ry) +
    curve(x - kx, y + ry, x - rx, y + ky, x - rx, y) +
    curve(x - rx, y - ky, x - kx, y - ry, x, y - ry) +
    curve(x + kx, y - ry, x + rx, y - ky, x + rx, y) + "h "
}

/** The mark at the end of a line that arrives from (fx, fy). */
const lineEnding = (
  style: string,
  x: number,
  y: number,
  fx: number,
  fy: number,
  width: number,
  fills: boolean
): string => {
  const length = Math.hypot(x - fx, y - fy)
  if (length === 0) return ""
  const ux = (x - fx) / length
  const uy = (y - fy) / length
  const size = Math.max(1, width) * 3
  const at = (along: number, across: number): ReadonlyArray<number> => [
    x + (along * ux - across * uy) * size,
    y + (along * uy + across * ux) * size
  ]
  const paint = fills ? "b\n" : "s\n"
  switch (style) {
    case "OpenArrow":
      return `${line([...at(-1.7, 1), x, y, ...at(-1.7, -1)])}S\n`
    case "ClosedArrow":
      return `${line([...at(-1.7, 1), x, y, ...at(-1.7, -1)])}${paint}`
    case "ROpenArrow":
      return `${line([...at(1.7, 1), x, y, ...at(1.7, -1)])}S\n`
    case "RClosedArrow":
      return `${line([...at(1.7, 1), x, y, ...at(1.7, -1)])}${paint}`
    case "Butt":
      return `${line([...at(0, 1), ...at(0, -1)])}S\n`
    case "Slash":
      return `${line([...at(-0.5, -0.87), ...at(0.5, 0.87)])}S\n`
    case "Square":
      return `${line([...at(-1, 1), ...at(1, 1), ...at(1, -1), ...at(-1, -1)])}${paint}`
    case "Diamond":
      return `${line([...at(-1, 0), ...at(0, 1), ...at(1, 0), ...at(0, -1)])}${paint}`
    case "Circle":
      return `${ellipse(x, y, size, size)}${paint}`
    default:
      return ""
  }
}

// -- Text -----------------------------------------------------------------------------

interface TextStyle {
  readonly fontName: string
  /** 0 asks for a size that fits. */
  readonly size: number
  /** What sets the colour. */
  readonly color: string
}

/** Reads a default appearance such as `/Helv 12 Tf 0 g`. */
const readStyle = (text: string): TextStyle => {
  let fontName = ""
  let size = 0
  let color = "0 g\n"
  let numbers: Array<number> = []
  for (const token of tokenizeStream(binaryStringToBytes(text))) {
    if (token._tag === "Number") numbers.push(token.value)
    else if (token._tag === "Name") fontName = token.value
    else if (token._tag === "Op") {
      if (token.name === "Tf") size = Math.abs(numbers[0] ?? 0)
      else if (token.name === "g" || token.name === "rg" || token.name === "k") color = colorOperator(numbers, false)
      numbers = []
    }
  }
  return { fontName, size, color }
}

/** A font as a resource, with the codes that show characters in it. */
interface Writer {
  readonly resource: PdfValue
  readonly font: Font
  readonly encode: (char: string) => number | undefined
}

/** Helvetica, or another standard font, with codes for just the characters of a text. */
const standardWriter = (loader: Loader, name: string, text: string): Effect.Effect<Writer, OfficeError> =>
  Effect.gen(function*() {
    const codes = new Map<string, number>()
    const names: Array<PdfValue> = [32]
    for (const char of [" ", ...Array.from(text)]) {
      const point = Option.getOrElse(Str.codePointAt(0)(char), () => 0)
      if (codes.has(char) || point < 32 || codes.size > 220) continue
      codes.set(char, 32 + codes.size)
      names.push(pdfName(point === 32 ? "space" : `u${Str.padStart(4, "0")(Str.toUpperCase(point.toString(16)))}`))
    }
    const resource = pdfDict([
      ["Type", pdfName("Font")],
      ["Subtype", pdfName("Type1")],
      ["BaseFont", pdfName(name)],
      ["Encoding", pdfDict([["Type", pdfName("Encoding")], ["Differences", pdfArray(names)]])]
    ])
    return { resource, font: yield* loadFont(loader, resource), encode: (char) => codes.get(char) }
  })

const readWriter = (
  loader: Loader,
  settings: FormSettings,
  own: PdfValue | undefined,
  style: TextStyle,
  text: string
): Effect.Effect<Writer, OfficeError> =>
  Effect.gen(function*() {
    const fontsOf = (holder: PdfValue | undefined): PdfValue | undefined => {
      const resources = loader.resolve(holder)
      const fonts = isDict(resources) ? loader.resolve(resources.entries.get("Font")) : undefined
      return isDict(fonts) ? fonts.entries.get(style.fontName) : undefined
    }
    const resource = fontsOf(own) ?? fontsOf(settings.form?.entries.get("DR"))
    if (resource !== undefined) {
      const font = yield* loadFont(loader, resource)
      if (font.glyphs._tag === "Simple") {
        const codes = new Map<string, number>()
        for (let code = 255; code >= 0; code--) codes.set(font.text(code), code)
        if (Arr.every(Array.from(text), (char) => char < " " || codes.has(char))) {
          return { resource, font, encode: (char) => codes.get(char) }
        }
      }
      const name = /times|serif|roman/i.test(font.name)
        ? "Times-Roman"
        : /cour/i.test(font.name)
        ? "Courier"
        : "Helvetica"
      return yield* standardWriter(loader, name, text)
    }
    return yield* standardWriter(loader, "Helvetica", text)
  })

const widthOf = (writer: Writer, text: string): number => {
  let total = 0
  for (const char of text) {
    const code = writer.encode(char)
    if (code !== undefined) total += writer.font.width(code)
  }
  return total
}

const showText = (writer: Writer, text: string): string => {
  let hex = ""
  for (const char of text) {
    const code = writer.encode(char)
    if (code !== undefined) hex += Str.padStart(2, "0")(code.toString(16))
  }
  return `<${hex}> Tj\n`
}

/** Breaks text into lines no wider than `room`, for a font size of 1. */
const wrap = (writer: Writer, text: string, room: number): ReadonlyArray<string> => {
  const out: Array<string> = []
  for (const paragraph of Str.split(/\r\n|\r|\n/)(text)) {
    let current = ""
    for (const word of Str.split(/(?<= )/)(paragraph)) {
      if (current !== "" && widthOf(writer, Str.trimEnd(current + word)) > room) {
        out.push(Str.trimEnd(current))
        current = ""
      }
      current += word
      // A word wider than the line is cut
      while (Array.from(current).length > 1 && widthOf(writer, Str.trimEnd(current)) > room) {
        const chars = Array.from(current)
        let count = 1
        while (count < chars.length - 1 && widthOf(writer, Arr.join(chars.slice(0, count + 1), "")) <= room) count++
        out.push(Arr.join(chars.slice(0, count), ""))
        current = Arr.join(chars.slice(count), "")
      }
    }
    out.push(Str.trimEnd(current))
  }
  return out
}

interface TextBox {
  readonly width: number
  readonly height: number
  readonly padding: number
  /** 0 left, 1 centred, 2 right. */
  readonly align: number
  readonly multiline: boolean
  /** The number of equal cells the characters go in. */
  readonly cells: number | undefined
}

const lineHeight = 1.15

/** Writes text into a box whose bottom left corner is the origin. */
const writeText = (writer: Writer, style: TextStyle, text: string, box: TextBox): string => {
  const { font } = writer
  const room = Math.max(1, box.width - box.padding * 2)
  const tall = Math.max(1, box.height - box.padding * 2)
  const extent = Math.max(0.5, font.ascent - font.descent)
  let { size } = style
  let lines: ReadonlyArray<string> = [Str.replaceAll(/[\r\n]+/g, " ")(text)]
  if (box.multiline) {
    if (size === 0) {
      size = 12
      while (size > 4 && wrap(writer, text, room / size).length * size * lineHeight > tall) size -= 0.5
    }
    lines = wrap(writer, text, room / size)
  } else if (size === 0) {
    const width = widthOf(writer, lines[0]!)
    size = clamp(tall / extent, 2, Math.max(2, box.cells === undefined && width > 0 ? room / width : Infinity))
  }
  const top = box.multiline
    ? box.height - box.padding - font.ascent * size
    : (box.height - extent * size) / 2 - font.descent * size
  let out = `BT\n${style.color}/F ${n(size)} Tf\n`
  if (box.cells !== undefined) {
    const cell = box.width / box.cells
    const chars = Array.from(lines[0]!).slice(0, box.cells)
    const first = box.align === 2 ? box.cells - chars.length : box.align === 1 ? (box.cells - chars.length) >> 1 : 0
    for (const [i, char] of chars.entries()) {
      out += `1 0 0 1 ${n((first + i + 0.5) * cell - widthOf(writer, char) * size / 2)} ${n(top)} Tm ${
        showText(writer, char)
      }`
    }
    return out + "ET\n"
  }
  for (const [i, content] of lines.entries()) {
    const y = top - i * size * lineHeight
    if (y < -size) break
    const spare = box.width - box.padding * 2 - widthOf(writer, content) * size
    const x = box.padding + (box.align === 1 ? spare / 2 : box.align === 2 ? spare : 0)
    out += `1 0 0 1 ${n(x)} ${n(y)} Tm ${showText(writer, content)}`
  }
  return out + "ET\n"
}

// -- Annotations ------------------------------------------------------------------------

const drawing = (content: string, font?: PdfValue): PdfStream =>
  pdfStream([
    ["Resources", font === undefined ? pdfDict([]) : pdfDict([["Font", pdfDict([["F", font]])]])],
    ["Group", pdfDict([["S", pdfName("Transparency")]])]
  ], binaryStringToBytes(content))

/**
 * What an annotation without an appearance looks like, in the page's space. `undefined`
 * means that it shows nothing or is of a kind that viewers draw in their own way.
 */
export const drawAnnotation = (
  loader: Loader,
  annotation: PdfDict,
  settings: FormSettings
): Effect.Effect<PdfStream | undefined, OfficeError> =>
  Effect.gen(function*() {
    const entry = (key: string) => loader.resolve(annotation.entries.get(key))
    const numbers = (key: string) => numbersIn(loader, annotation.entries.get(key))
    const subtype = entry("Subtype")
    if (!isName(subtype)) return undefined
    const [rx0 = 0, ry0 = 0, rx1 = 0, ry1 = 0] = numbers("Rect")
    const left = Math.min(rx0, rx1)
    const bottom = Math.min(ry0, ry1)
    const width = Math.abs(rx1 - rx0)
    const height = Math.abs(ry1 - ry0)
    if (subtype.value === "Widget") return yield* drawField(loader, annotation, settings, left, bottom, width, height)

    const borderStyle = entry("BS")
    const border = numbers("Border")
    const ownWidth = isDict(borderStyle) ? loader.resolve(borderStyle.entries.get("W")) : undefined
    const lineWidth = typeof ownWidth === "number" ? ownWidth : border[2] ?? 1
    const styleName = isDict(borderStyle) ? loader.resolve(borderStyle.entries.get("S")) : undefined
    const dashes = isDict(borderStyle)
      ? isName(styleName) && styleName.value === "D"
        ? numbersIn(loader, borderStyle.entries.get("D"))
        : undefined
      : Arr.flatMap(
        isArray(entry("Border")) ? [(entry("Border") as { readonly items: ReadonlyArray<PdfValue> }).items[3]] : [],
        (item) => numbersIn(loader, item)
      )
    const dash = dashes === undefined || (dashes.length === 0 && !isDict(borderStyle))
      ? ""
      : `[${Arr.join(Arr.map(dashes.length === 0 ? [3] : dashes, n), " ")}] 0 d\n`
    const color = numbers("C")
    const interior = numbers("IC")
    const stroke = colorOperator(color.length === 0 ? [0] : color, true)
    const outlined = lineWidth > 0
    const setup = `${n(lineWidth)} w\n${dash}${stroke}${colorOperator(interior, false)}`
    const paint = interior.length > 0 ? outlined ? "B\n" : "f\n" : outlined ? "S\n" : "n\n"

    switch (subtype.value) {
      case "Highlight":
      case "Underline":
      case "StrikeOut":
      case "Squiggly": {
        const quads = numbers("QuadPoints")
        const points = quads.length >= 8
          ? quads
          : [left, bottom + height, left + width, bottom + height, left, bottom, left + width, bottom]
        const ink = color.length === 0 ? subtype.value === "Highlight" ? [1, 1, 0] : [0] : color
        let out = colorOperator(ink, subtype.value !== "Highlight")
        for (let i = 0; i + 8 <= points.length; i += 8) {
          // Upper left, upper right, lower left, lower right, as writers order them
          const [ax, ay, bx, by, cx, cy, dx, dy] = points.slice(i, i + 8) as [
            number,
            number,
            number,
            number,
            number,
            number,
            number,
            number
          ]
          const tall = Math.hypot(ax - cx, ay - cy)
          const up = (part: number): readonly [number, number, number, number] => [
            cx + (ax - cx) * part,
            cy + (ay - cy) * part,
            dx + (bx - dx) * part,
            dy + (by - dy) * part
          ]
          if (subtype.value === "Highlight") {
            out += `${line([ax, ay, bx, by, dx, dy, cx, cy])}h f\n`
            continue
          }
          const thick = Math.max(0.5, tall / 16)
          out += `${n(thick)} w\n`
          if (subtype.value === "Squiggly") {
            const [x0, y0, x1, y1] = up(0.06)
            const [tx0, ty0, tx1, ty1] = up(0.16)
            const waves = Math.max(1, Math.round(Math.hypot(x1 - x0, y1 - y0) / Math.max(1, tall / 8)))
            const path: Array<number> = []
            for (let k = 0; k <= waves; k++) {
              const t = k / waves
              path.push(
                k % 2 === 0 ? x0 + (x1 - x0) * t : tx0 + (tx1 - tx0) * t,
                k % 2 === 0 ? y0 + (y1 - y0) * t : ty0 + (ty1 - ty0) * t
              )
            }
            out += `${line(path)}S\n`
          } else out += `${line(up(subtype.value === "Underline" ? 0.09 : 0.42))}S\n`
        }
        return drawing(out)
      }
      case "Square":
      case "Circle": {
        const [dl = 0, db = 0, dr = 0, dt = 0] = numbers("RD")
        const x = left + dl + lineWidth / 2
        const y = bottom + db + lineWidth / 2
        const w = width - dl - dr - lineWidth
        const h = height - db - dt - lineWidth
        if (!(w > 0) || !(h > 0) || (color.length === 0 && interior.length === 0)) return undefined
        const shape = subtype.value === "Square"
          ? `${n(x)} ${n(y)} ${n(w)} ${n(h)} re `
          : ellipse(x + w / 2, y + h / 2, w / 2, h / 2)
        return drawing(`${setup}${shape}${paint}`)
      }
      case "Line":
      case "PolyLine":
      case "Polygon": {
        const points = numbers(subtype.value === "Line" ? "L" : "Vertices")
        const count = points.length
        if (count < 4) return undefined
        if (subtype.value === "Polygon") return drawing(`${setup}${line(points)}h ${paint}`)
        if (!outlined) return undefined
        const endings = entry("LE")
        const names = Arr.map(isArray(endings) ? endings.items : [], (item) => {
          const name = loader.resolve(item)
          return isName(name) ? name.value : "None"
        })
        const fills = interior.length > 0
        return drawing(
          `${setup}${line(points)}S\n[] 0 d\n` +
            lineEnding(names[0] ?? "None", points[0]!, points[1]!, points[2]!, points[3]!, lineWidth, fills) +
            lineEnding(
              names[1] ?? "None",
              points[count - 2]!,
              points[count - 1]!,
              points[count - 4]!,
              points[count - 3]!,
              lineWidth,
              fills
            )
        )
      }
      case "Ink": {
        const strokes = entry("InkList")
        if (!isArray(strokes) || !outlined) return undefined
        return drawing(
          `${setup}1 J 1 j\n` + Arr.join(Arr.map(strokes.items, (item) => `${line(numbersIn(loader, item))}S\n`), "")
        )
      }
      case "FreeText": {
        const contents = entry("Contents")
        const appearance = entry("DA")
        const align = entry("Q")
        const style = readStyle(isString(appearance) ? decodePdfString(appearance) : "")
        const text = isString(contents) ? decodePdfString(contents) : ""
        const writer = yield* readWriter(loader, settings, undefined, style, text)
        const [dl = 0, db = 0, dr = 0, dt = 0] = numbers("RD")
        const w = width - dl - dr
        const h = height - db - dt
        const written = writeText(writer, style, text, {
          width: w,
          height: h,
          padding: lineWidth + 1,
          align: typeof align === "number" ? align : 0,
          multiline: true,
          cells: undefined
        })
        // The colour of free text is that of its box, whose edge is drawn in the colour of the text
        const edge = isDict(borderStyle) || border.length > 0 ? lineWidth : 0
        const back = color.length === 0 ? "" : `${colorOperator(color, false)}0 0 ${n(w)} ${n(h)} re f\n`
        const frame = edge > 0
          ? `${n(edge)} w ${dash}0 G ${n(edge / 2)} ${n(edge / 2)} ${n(w - edge)} ${n(h - edge)} re S\n`
          : ""
        return drawing(`1 0 0 1 ${n(left + dl)} ${n(bottom + db)} cm\n${back}${frame}${written}`, writer.resource)
      }
      default:
        return undefined
    }
  })

// -- Form fields --------------------------------------------------------------------------

const drawField = (
  loader: Loader,
  widget: PdfDict,
  settings: FormSettings,
  left: number,
  bottom: number,
  outerWidth: number,
  outerHeight: number
): Effect.Effect<PdfStream | undefined, OfficeError> =>
  Effect.gen(function*() {
    /** An entry of the widget, else of the fields it belongs to. */
    const inherited = (key: string): PdfValue | undefined => {
      let holder: PdfValue | undefined = widget
      for (let depth = 0; depth < 32 && isDict(holder); depth++) {
        const value = loader.resolve(holder.entries.get(key))
        if (value !== undefined && value !== null) return value
        holder = loader.resolve(holder.entries.get("Parent"))
      }
      return undefined
    }
    const type = inherited("FT")
    if (!isName(type) || !(outerWidth > 0) || !(outerHeight > 0)) return undefined
    const flagsValue = inherited("Ff")
    const flags = typeof flagsValue === "number" ? flagsValue : 0
    const characteristics = loader.resolve(widget.entries.get("MK"))
    const look = (key: string) => isDict(characteristics) ? loader.resolve(characteristics.entries.get(key)) : undefined
    const colorIn = (key: string) => numbersIn(loader, look(key))
    const borderStyle = loader.resolve(widget.entries.get("BS"))
    const styleOf = (key: string) => isDict(borderStyle) ? loader.resolve(borderStyle.entries.get(key)) : undefined
    const givenWidth = styleOf("W") ?? numbersIn(loader, widget.entries.get("Border"))[2]
    const borderColor = colorIn("BC")
    const lineWidth = typeof givenWidth === "number" ? givenWidth : 1
    const kind = styleOf("S")
    const kindName = isName(kind) ? kind.value : "S"

    // A field can be turned in its rectangle
    const turnValue = look("R")
    const turn = typeof turnValue === "number" ? ((turnValue % 360) + 360) % 360 : 0
    const sideways = turn === 90 || turn === 270
    const width = sideways ? outerHeight : outerWidth
    const height = sideways ? outerWidth : outerHeight
    const place = turn === 90
      ? `0 1 -1 0 ${n(left + outerWidth)} ${n(bottom)} cm\n`
      : turn === 180
      ? `-1 0 0 -1 ${n(left + outerWidth)} ${n(bottom + outerHeight)} cm\n`
      : turn === 270
      ? `0 -1 1 0 ${n(left)} ${n(bottom + outerHeight)} cm\n`
      : `1 0 0 1 ${n(left)} ${n(bottom)} cm\n`

    const button = type.value === "Btn"
    const radio = button && (flags & 0x8000) !== 0
    let out = place
    const fill = colorIn("BG")
    const inset = lineWidth / 2
    const half = Math.min(width, height) / 2
    const frame = (shrink: number): string =>
      radio
        ? ellipse(width / 2, height / 2, half - shrink, half - shrink)
        : `${n(shrink)} ${n(shrink)} ${n(width - shrink * 2)} ${n(height - shrink * 2)} re `
    if (fill.length > 0) out += `${colorOperator(fill, false)}${frame(0)}f\n`
    if (borderColor.length > 0 && lineWidth > 0) {
      const dash = numbersIn(loader, isDict(borderStyle) ? borderStyle.entries.get("D") : undefined)
      out += `q ${n(lineWidth)} w ${colorOperator(borderColor, true)}`
      if (kindName === "D") out += `[${Arr.join(Arr.map(dash.length === 0 ? [3] : dash, n), " ")}] 0 d `
      out += kindName === "U" ? `0 ${n(inset)} m ${n(width)} ${n(inset)} l S Q\n` : `${frame(inset)}S Q\n`
      if (!radio && (kindName === "B" || kindName === "I")) {
        const w = lineWidth
        const corner = (points: ReadonlyArray<number>, gray: number) => `${n(gray)} g ${line(points)}h f\n`
        const light = [
          w,
          w,
          w,
          height - w,
          width - w,
          height - w,
          width - w * 2,
          height - w * 2,
          w * 2,
          height - w * 2,
          w * 2,
          w * 2
        ]
        const dark = [
          w,
          w,
          width - w,
          w,
          width - w,
          height - w,
          width - w * 2,
          height - w * 2,
          width - w * 2,
          w * 2,
          w * 2,
          w * 2
        ]
        out += corner(light, kindName === "B" ? 1 : 0.5) + corner(dark, kindName === "B" ? 0.5 : 0.75)
      }
    }
    const raised = kindName === "B" || kindName === "I" ? 2 : 1
    const padding = Math.max(1, lineWidth * raised) + 1

    const appearance = inherited("DA") ?? loader.resolve(settings.form?.entries.get("DA"))
    const style = readStyle(isString(appearance) ? decodePdfString(appearance) : "")
    const resources = inherited("DR")
    const alignValue = inherited("Q") ?? loader.resolve(settings.form?.entries.get("Q"))
    const align = typeof alignValue === "number" ? alignValue : 0
    const textOf = (value: PdfValue | undefined): string | undefined => {
      const resolved = loader.resolve(value)
      return isString(resolved) ? decodePdfString(resolved) : isName(resolved) ? resolved.value : undefined
    }

    if (button) {
      if ((flags & 0x10000) !== 0) {
        const caption = textOf(look("CA")) ?? ""
        if (Str.isEmpty(caption)) return drawing(out)
        const writer = yield* readWriter(loader, settings, resources, style, caption)
        out += writeText(writer, style, caption, {
          width,
          height,
          padding,
          align: 1,
          multiline: false,
          cells: undefined
        })
        return drawing(out, writer.resource)
      }
      const chosen = loader.resolve(widget.entries.get("AS")) ?? inherited("V")
      if (!isName(chosen) || chosen.value === "Off") return drawing(out)
      const mark = textOf(look("CA")) ?? (radio ? "l" : "4")
      const dingbats = pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName("Type1")],
        ["BaseFont", pdfName("ZapfDingbats")]
      ])
      const font = yield* loadFont(loader, dingbats)
      const writer: Writer = {
        resource: dingbats,
        font,
        encode: (char) => Option.getOrElse(Str.charCodeAt(0)(char), () => 0) & 0xff
      }
      const size = style.size > 0 ? style.size : Math.max(2, Math.min(width, height) - padding * 2)
      out += `BT ${style.color}/F ${n(size)} Tf ${n((width - widthOf(writer, mark) * size) / 2)} ${
        n(height / 2 - size * 0.35)
      } Td ${showText(writer, mark)}ET\n`
      return drawing(out, dingbats)
    }

    const inside = (content: string) =>
      `q ${n(lineWidth)} ${n(lineWidth)} ${n(width - lineWidth * 2)} ${n(height - lineWidth * 2)} re W n\n${content}Q\n`

    if (type.value === "Tx") {
      const value = textOf(inherited("V")) ?? ""
      if (Str.isEmpty(value)) return drawing(out)
      const most = inherited("MaxLen")
      const shown = (flags & 0x2000) !== 0 ? Str.repeat(Array.from(value).length)("*") : value
      const writer = yield* readWriter(loader, settings, resources, style, shown)
      out += inside(writeText(writer, style, shown, {
        width,
        height,
        padding,
        align,
        multiline: (flags & 0x1000) !== 0,
        cells: (flags & 0x1000000) !== 0 && typeof most === "number" && most > 0 ? most : undefined
      }))
      return drawing(out, writer.resource)
    }

    if (type.value === "Ch") {
      const optionsValue = inherited("Opt")
      const options = Arr.flatMap(isArray(optionsValue) ? optionsValue.items : [], (item) => {
        const option = loader.resolve(item)
        const stored = isArray(option) ? textOf(option.items[0]) : textOf(option)
        if (stored === undefined) return []
        return [{ stored, shown: isArray(option) ? textOf(option.items[1]) ?? stored : stored }]
      })
      const value = inherited("V")
      const values = Arr.flatMap(isArray(value) ? value.items : [value], (item) => {
        const chosen = textOf(item)
        return chosen === undefined ? [] : [chosen]
      })
      const indices = numbersIn(loader, inherited("I"))
      const isChosen = (index: number): boolean =>
        indices.length > 0 ? indices.includes(index) : values.includes(options[index]!.stored)
      if ((flags & 0x20000) !== 0) {
        const chosen = Option.getOrElse(Arr.findFirstIndex(options, (_, index) => isChosen(index)), () => -1)
        const shown = values.length === 0 ? "" : options[chosen]?.shown ?? values[0]!
        if (Str.isEmpty(shown)) return drawing(out)
        const writer = yield* readWriter(loader, settings, resources, style, shown)
        out += inside(
          writeText(writer, style, shown, { width, height, padding, align, multiline: false, cells: undefined })
        )
        return drawing(out, writer.resource)
      }
      const writer = yield* readWriter(
        loader,
        settings,
        resources,
        style,
        Arr.join(Arr.map(options, ({ shown }) => shown), "")
      )
      const size = style.size > 0 ? style.size : 12
      const step = size * lineHeight
      const topValue = inherited("TI")
      const top = typeof topValue === "number" ? Math.max(0, topValue) : 0
      let list = ""
      for (let index = top; index < options.length; index++) {
        const y = height - lineWidth - (index - top + 1) * step
        if (y < -step) break
        if (isChosen(index)) {
          list += `0.6 0.757 0.855 rg ${n(lineWidth)} ${n(y)} ${n(width - lineWidth * 2)} ${n(step)} re f\n`
        }
        const spare = width - padding * 2 - widthOf(writer, options[index]!.shown) * size
        list += `BT ${style.color}/F ${n(size)} Tf ${
          n(padding + (align === 1 ? spare / 2 : align === 2 ? spare : 0))
        } ${n(y - writer.font.descent * size)} Td ${showText(writer, options[index]!.shown)}ET\n`
      }
      out += inside(list)
      return drawing(out, writer.resource)
    }
    return fill.length > 0 || borderColor.length > 0 ? drawing(out) : undefined
  })
