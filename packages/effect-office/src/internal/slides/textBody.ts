/**
 * Lays out the text of a shape as PowerPoint does, and draws it as outlines. All lengths are in
 * points.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import type { Color } from "../colorGlyphs/paint.ts"
import { divideByFont } from "../fontList.ts"
import { middleOf, type TextOrientation } from "../fontShape.ts"
import { type Glyph, spacedFeatures } from "../pdfFonts.ts"
import {
  alignOffset,
  type LayoutOptions,
  layoutRuns,
  type Line as LaidLine,
  type Piece,
  type Run,
  type RunStyle
} from "../pdfRichText.ts"
import { shrunk } from "../pptxFit.ts"
import { type Matrix, multiply, Path } from "../render/geometry.ts"
import { type Effects, hasEffects, withEffects } from "./effect.ts"
import { type Fill, mainColor, paintWith, type PictureFill, pictureMarkup } from "./fill.ts"
import { type Line, strokeMarkup } from "./line.ts"
import { type Canvas, escaped, matrixText, pathData, type Rect, rectAttributes, shown } from "./svgCanvas.ts"
import type { TextFont } from "./textFont.ts"
import { makeWarpMap, type TextWarp, type WarpMap, warpPath } from "./textWarp.ts"

export type UnderlineStyle = "single" | "double" | "heavy" | "dotted" | "dashed" | "wavy"

/** How a run of text looks, apart from its font. */
export interface TextLook {
  readonly fill: Fill
  /** The outline of the letters. */
  readonly line?: Line | undefined
  readonly highlight?: Fill | undefined
  readonly underline?: UnderlineStyle | undefined
  /** Only when it is not that of the text. */
  readonly underlineFill?: Fill | undefined
  readonly strike?: "single" | "double" | undefined
  readonly effects?: Effects | undefined
  readonly link?: string | undefined
}

export interface TextPiece {
  readonly text: string
  /** The fonts of the text: letters the first lacks come from those after it. */
  readonly fonts: Arr.NonEmptyReadonlyArray<TextFont>
  readonly size: number
  /** The size the height of the line goes by, when the letters are smaller, as raised ones are. */
  readonly lineSize?: number | undefined
  /** How far up the letters are moved. */
  readonly raised: number
  readonly spacing: number
  readonly kerned: boolean
  readonly look: TextLook
}

/** The space between lines and paragraphs: a share of the height of a line, or points. */
export type Space =
  | { readonly _tag: "Percent"; readonly value: number }
  | { readonly _tag: "Points"; readonly value: number }

export type Bullet =
  | { readonly _tag: "Text"; readonly piece: TextPiece }
  | { readonly _tag: "Picture"; readonly picture: PictureFill; readonly width: number; readonly height: number }

export interface TabStop {
  readonly at: number
  readonly align: "left" | "center" | "right" | "decimal"
}

export interface TextParagraph {
  readonly pieces: ReadonlyArray<TextPiece>
  /** What an empty line is as tall as. */
  readonly empty: TextPiece
  readonly marginLeft: number
  readonly marginRight: number
  /** Where the first line starts, or its bullet, from the margin. */
  readonly indent: number
  readonly align: "left" | "center" | "right" | "justify" | "all"
  readonly rightToLeft: boolean
  readonly lineSpacing: Space
  readonly before: Space
  readonly after: Space
  readonly tabs: ReadonlyArray<TabStop>
  readonly defaultTab: number
  readonly bullet?: Bullet | undefined
}

/** Which way lines run: across, turned to either side, or down with letters that stand. */
export type TextDirection =
  | "across"
  | "right"
  | "left"
  | "down"
  | "downFromLeft"
  | "stacked"
  | "stackedFromRight"

export interface TextBody {
  readonly paragraphs: ReadonlyArray<TextParagraph>
  readonly insets: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number }
  readonly anchor: "top" | "middle" | "bottom"
  /** Whether the text as a whole goes in the middle, as wide as its widest line. */
  readonly centered: boolean
  readonly wrap: boolean
  readonly columns: number
  readonly gap: number
  readonly direction: TextDirection
  /** How much of its size and line spacing the text keeps, when it is shrunk to fit. */
  readonly scale: number
  readonly spacingCut: number
  readonly warp?: TextWarp | undefined
}

interface Styled {
  readonly font: TextFont
  readonly look: TextLook
}

interface PlacedLine {
  readonly line: LaidLine<Styled>
  readonly x: number
  readonly top: number
  readonly height: number
  readonly baseline: number
  readonly bullet?:
    | { readonly _tag: "Text"; readonly line: LaidLine<Styled>; readonly x: number }
    | { readonly _tag: "Picture"; readonly picture: PictureFill; readonly box: Rect }
    | undefined
}

export interface LaidText {
  readonly lines: ReadonlyArray<PlacedLine>
  readonly height: number
  /** The width of the widest line. */
  readonly width: number
}

/** A line is this tall for text of size 1, in every font. */
export const lineHeight = 1.2

// PowerPoint joins no letters that do not have to be
const noLigatures = { liga: false, clig: false, dlig: false, kern: false }
const kernedOnly = { liga: false, clig: false, dlig: false }

const runsOf = (piece: TextPiece, scale: number, vertical: TextOrientation | undefined): ReadonlyArray<Run<Styled>> => {
  const { fonts, kerned, look, raised, spacing } = piece
  const size = shrunk(piece.size, scale)
  const known = new Map<TextFont, RunStyle<Styled>>()
  const inFont = (font: TextFont): RunStyle<Styled> => {
    const made = known.get(font)
    if (made !== undefined) return made
    const style: RunStyle<Styled> = {
      font: { font, look },
      face: font.face,
      mainFace: fonts[0].face,
      inFontFor: (text) => inFont(divideByFont(fonts, text)[0]?.font ?? fonts[0]),
      size,
      lineSize: shrunk(piece.lineSize ?? piece.size, scale),
      rise: raised * scale,
      color: "",
      underline: false,
      strike: false,
      highlight: undefined,
      characterSpacing: spacing,
      features: kerned ? kernedOnly : noLigatures,
      link: undefined,
      vertical,
      combined: false
    }
    known.set(font, style)
    return style
  }
  if (piece.text === "") return [{ text: "", style: inFont(fonts[0]) }]
  return Arr.map(divideByFont(fonts, piece.text), ({ font, text }) => ({ text, style: inFont(font) }))
}

const spaceOf = (space: Space, line: number): number => space._tag === "Points" ? space.value : space.value * line

/** How far down the baseline is in a line, before its spacing. */
const riseOf = (line: LaidLine<Styled>, empty: RunStyle<Styled>): number => {
  const styles = line.pieces.length === 0 ? [empty] : Arr.map(line.pieces, (piece) => piece.style)
  return Arr.reduce(styles, 0, (most, { font, lineSize }) => Math.max(most, font.font.rise * lineSize * lineHeight))
}

const orientationFor = (direction: TextDirection): TextOrientation | undefined =>
  direction === "down" || direction === "downFromLeft"
    ? "mixed"
    : direction === "stacked" || direction === "stackedFromRight"
    ? "upright"
    : undefined

/** Whether lines run along the height of the shape. */
export const isTurned = (direction: TextDirection): boolean => direction !== "across"

/** Lays text out in a room `width` wide. Text in columns goes on to the next below `height`. */
export const layoutText = (body: TextBody, width: number, height: number): LaidText => {
  const vertical = orientationFor(body.direction)
  const columns = Math.max(1, body.columns)
  const columnWidth = Math.max(1, (width - body.gap * (columns - 1)) / columns)
  const lines: Array<PlacedLine> = []
  let [column, y, tallest, widest] = [0, 0, 0, 0]
  let waiting = 0
  Arr.forEach(body.paragraphs, (paragraph, index) => {
    const { bullet, indent, marginLeft, marginRight, rightToLeft } = paragraph
    const runs = Arr.flatMap(paragraph.pieces, (piece) => runsOf(piece, body.scale, vertical))
    const empty = runsOf({ ...paragraph.empty, text: "" }, body.scale, vertical)[0]!.style
    const bulletLine = bullet?._tag === "Text"
      ? layoutRuns(runsOf(bullet.piece, body.scale, vertical), { lineHeight, empty }).lines[0]
      : undefined
    const bulletWidth = bullet?._tag === "Picture" ? bullet.width * body.scale : bulletLine?.width ?? 0
    const bulletAt = marginLeft + indent
    const textAt = bullet === undefined ? bulletAt : Math.max(marginLeft, bulletAt + bulletWidth)
    const room = columnWidth - marginLeft - marginRight
    const stops = paragraph.tabs
    const options: LayoutOptions<Styled> = {
      ...(body.wrap ? { width: Math.max(1, room) } : {}),
      indent: textAt - marginLeft,
      align: paragraph.align === "all" ? "justify" : paragraph.align,
      direction: rightToLeft ? "rtl" : "ltr",
      lineHeight,
      empty,
      endsParagraph: paragraph.align !== "all",
      tabs: {
        start: (isFirst) => isFirst ? textAt : marginLeft,
        next: (x) => {
          const own = Arr.filter(stops, (stop) => stop.at > x + 0.01)[0]
          if (own !== undefined) return own
          if (x < marginLeft - 0.01) return { at: marginLeft, align: "left" }
          const step = Math.max(1, paragraph.defaultTab)
          return { at: (Math.floor(x / step + 1e-6) + 1) * step, align: "left" }
        }
      }
    }
    const laid = layoutRuns(runs, options)
    const first = laid.lines[0]
    // The space around paragraphs is between them, not at the edges
    const gap = index === 0 ? 0 : waiting + spaceOf(paragraph.before, first?.height ?? 0)
    y += gap
    Arr.forEach(laid.lines, (line, i) => {
      const { lineSpacing } = paragraph
      const spaced = lineSpacing._tag === "Points"
        ? lineSpacing.value
        : line.height * Math.max(0.1, lineSpacing.value - body.spacingCut)
      if (column < columns - 1 && y > 0 && y + spaced > height + 0.01) {
        column++
        y = 0
      }
      const left = column * (columnWidth + body.gap)
      const x = left + (rightToLeft ? marginRight : marginLeft) + alignOffset(line, room, options.align)
      const baseline = vertical === undefined
        // What is added to a line, or taken from it, is over the letters
        ? riseOf(line, empty) + spaced - line.height
        : spaced - line.height / 2
      const place = (() => {
        if (i > 0 || bullet === undefined || line.pieces.length === 0) return undefined
        const before = textAt - bulletAt
        const at = rightToLeft ? x + line.width + before - bulletWidth : x - before
        if (bullet._tag === "Picture") {
          const high = bullet.height * body.scale
          const box = { x: at, y: y + baseline - high, width: bulletWidth, height: high }
          return { _tag: "Picture", picture: bullet.picture, box } as const
        }
        return bulletLine === undefined ? undefined : { _tag: "Text", line: bulletLine, x: at } as const
      })()
      lines.push({ line, x, top: y, height: spaced, baseline, bullet: place })
      widest = Math.max(widest, line.width + (line.rightToLeft ? marginRight : marginLeft) + Math.max(0, line.indent))
      y += spaced
      tallest = Math.max(tallest, y)
    })
    waiting = spaceOf(paragraph.after, laid.lines[laid.lines.length - 1]?.height ?? 0)
  })
  return { lines, height: tallest, width: widest }
}

const flat = (path: Path, m: Matrix, onto: Path): void => onto.add(path, m)

/** A line of text to draw, with the glyphs that have colors of their own beside the others. */
const drawPiece = Effect.fnUntraced(function*(
  canvas: Canvas,
  piece: Piece<Styled>,
  options: {
    readonly x: number
    readonly baseline: number
    readonly wordSpacing: number
    readonly box: Rect
    readonly turned: number
    readonly warp?: WarpMap | undefined
  }
) {
  const { run, style, text } = piece
  const { features, font: { font, look }, rise, size, vertical } = style
  const { baseline, box, turned, wordSpacing } = options
  const glyphs = font.face.glyphs(
    text,
    style.characterSpacing === 0 ? features : { ...features, ...spacedFeatures },
    run,
    vertical
  )
  const unit = size / font.face.unitsPerEm
  const plain = new Path()
  const colored: Array<string> = []
  const middle = vertical === undefined ? 0 : middleOf(font.face) * unit
  const ink: Color = mainColor(look.fill) ?? { red: 0, green: 0, blue: 0, alpha: 1 }
  let at = options.x + piece.x
  const missing: Array<string> = []
  /** Where the glyph goes, from a space with y up where the size of the text is 1. */
  const placeOf = (glyph: Glyph): Matrix => {
    if (glyph.upright) {
      const [along, across] = font.upright(glyph)
      return [0, 0 - size, 0 - size, 0, at + along * size, baseline - rise - across * size]
    }
    const lean = font.slant ? size * 0.2126 : 0
    return [size, 0, lean, 0 - size, at + glyph.dx * unit, baseline - rise - (glyph.dy * unit - middle)]
  }
  for (const glyph of glyphs) {
    const place = placeOf(glyph)
    if (glyph.colored && font.colors !== undefined) {
      const paints = yield* font.colors.read(glyph.id, ink)
      const markup = canvas.glyphs.write(paints)
      const scale = 1 / font.face.unitsPerEm
      if (markup !== "") {
        const warped: Matrix = options.warp === undefined
          ? place
          : (() => {
            const eps = 1e-3
            const [wx0, wy0] = options.warp(place[4], place[5])
            const [wx1, wy1] = options.warp(place[4] + place[0] * eps, place[5] + place[1] * eps)
            const [wx2, wy2] = options.warp(place[4] + place[2] * eps, place[5] + place[3] * eps)
            return [(wx1 - wx0) / eps, (wy1 - wy0) / eps, (wx2 - wx0) / eps, (wy2 - wy0) / eps, wx0, wy0]
          })()
        colored.push(
          canvas.glyphs.moved(markup, [
            warped[0] * scale,
            warped[1] * scale,
            warped[2] * scale,
            warped[3] * scale,
            warped[4],
            warped[5]
          ])
        )
      }
    } else {
      const drawn = font.outline(glyph)
      if (drawn === undefined || !font.has(glyph.char)) missing.push(glyph.char)
      if (drawn !== undefined) flat(drawn.path, multiply(drawn.matrix, place), plain)
    }
    at += glyph.advance * unit + (glyph.endsLetter ? style.characterSpacing : 0) +
      (glyph.char === " " ? wordSpacing : 0)
  }
  const unseen = Str.replace(/[\s\p{Default_Ignorable_Code_Point}]/gu, "")(Arr.join(missing, ""))
  if (unseen !== "") {
    canvas.problem(`letters that no font at hand has, such as ${Arr.fromIterable(unseen)[0]}`)
  }
  const out: Array<string> = []
  if (!plain.isEmpty) {
    const shaped = options.warp === undefined ? plain : warpPath(plain, options.warp)
    const data = pathData(shaped)
    const paint = paintWith(canvas, "fill", look.fill, box, turned)
    const bold = font.embolden && look.line === undefined && look.fill._tag !== "None"
      ? `${paintWith(canvas, "stroke", look.fill, box, turned)} stroke-width="${shown(size * 0.035)}"`
      : ""
    if (look.fill._tag !== "None") out.push(`<path${paint}${bold} d="${data}"/>`)
    if (look.line !== undefined) out.push(strokeMarkup(canvas, shaped, look.line, box, turned))
  }
  return `${Arr.join(out, "")}${Arr.join(colored, "")}`
})

/** Lines under or through a piece of text. */
const marksOf = (
  canvas: Canvas,
  piece: Piece<Styled>,
  x: number,
  baseline: number,
  box: Rect,
  turned: number,
  warp?: WarpMap
): string => {
  const { font: { look }, rise, size, vertical } = piece.style
  if (look.underline === undefined && look.strike === undefined) return ""
  const thick = Math.max(0.35, size * 0.05)
  const from = x + piece.x
  const out: Array<string> = []
  const bar = (y: number, height: number, fill: Fill) => {
    if (warp !== undefined) {
      const p = new Path()
      const top = y - height / 2
      p.move(from, top)
      p.line(from + piece.width, top)
      p.line(from + piece.width, top + height)
      p.line(from, top + height)
      p.close()
      out.push(`<path${paintWith(canvas, "fill", fill, box, turned)} d="${pathData(warpPath(p, warp))}"/>`)
      return
    }
    out.push(
      `<rect${paintWith(canvas, "fill", fill, box, turned)}${
        rectAttributes({ x: from, y: y - height / 2, width: piece.width, height })
      }/>`
    )
  }
  const under = look.underlineFill ?? look.fill
  // On the left of the letters, when lines run down
  const underAt = vertical === undefined ? baseline - rise + size * 0.13 : baseline - rise + size * 0.58
  switch (look.underline) {
    case undefined:
      break
    case "single":
      bar(underAt, thick, under)
      break
    case "heavy":
      bar(underAt, thick * 2, under)
      break
    case "double":
      bar(underAt - thick * 0.9, thick * 0.8, under)
      bar(underAt + thick * 0.9, thick * 0.8, under)
      break
    default: {
      const stroke = `fill="none"${paintWith(canvas, "stroke", under, box, turned)} stroke-width="${shown(thick)}"`
      if (look.underline === "wavy") {
        if (!(size > 0) || !(piece.width > 0)) break
        const step = Math.max(0.5, size * 0.12)
        const count = Num.clamp(Math.round(piece.width / step), { minimum: 1, maximum: 500 })
        const wide = piece.width / count
        if (warp !== undefined) {
          const p = new Path()
          p.move(from, underAt)
          for (let i = 0; i < count; i++) {
            const x0 = from + i * wide
            const x1 = x0 + wide
            const cx = x0 + wide / 2
            const cy = underAt + (i % 2 === 0 ? -step : step)
            p.cubic(
              x0 + (cx - x0) * 2 / 3,
              underAt + (cy - underAt) * 2 / 3,
              x1 + (cx - x1) * 2 / 3,
              underAt + (cy - underAt) * 2 / 3,
              x1,
              underAt
            )
          }
          out.push(`<path ${stroke} d="${pathData(warpPath(p, warp))}"/>`)
        } else {
          const waves = Arr.makeBy(count, (i) => {
            const start = from + i * wide
            return `Q${shown(start + wide / 2)} ${shown(underAt + (i % 2 === 0 ? -step : step))} ${
              shown(start + wide)
            } ${shown(underAt)}`
          })
          out.push(`<path ${stroke} d="M${shown(from)} ${shown(underAt)}${Arr.join(waves, "")}"/>`)
        }
      } else {
        const dash = look.underline === "dotted" ? 1 : 4
        const dashAttr = `stroke-dasharray="${shown(thick * dash)} ${shown(thick * (dash === 1 ? 1 : 2))}"`
        if (warp !== undefined) {
          const p = new Path()
          p.move(from, underAt)
          p.line(from + piece.width, underAt)
          out.push(`<path ${stroke} ${dashAttr} d="${pathData(warpPath(p, warp))}"/>`)
        } else {
          out.push(
            `<path ${stroke} ${dashAttr} d="M${shown(from)} ${shown(underAt)}h${shown(piece.width)}"/>`
          )
        }
      }
    }
  }
  const through = vertical === undefined ? baseline - rise - size * 0.26 : baseline - rise
  if (look.strike === "single") bar(through, thick, look.fill)
  if (look.strike === "double") {
    bar(through - thick, thick * 0.8, look.fill)
    bar(through + thick, thick * 0.8, look.fill)
  }
  return Arr.join(out, "")
}

const drawLine = Effect.fnUntraced(function*(
  canvas: Canvas,
  line: LaidLine<Styled>,
  place: { readonly x: number; readonly top: number; readonly height: number; readonly baseline: number },
  box: Rect,
  turned: number,
  warp?: WarpMap
) {
  const out: Array<string> = []
  const { baseline, height, top, x } = place
  for (const piece of line.pieces) {
    const { highlight } = piece.style.font.look
    if (highlight === undefined) continue
    const area = { x: x + piece.x, y: top, width: piece.width, height }
    if (warp !== undefined) {
      const p = new Path()
      p.move(area.x, area.y)
      p.line(area.x + area.width, area.y)
      p.line(area.x + area.width, area.y + area.height)
      p.line(area.x, area.y + area.height)
      p.close()
      out.push(`<path${paintWith(canvas, "fill", highlight, area)} d="${pathData(warpPath(p, warp))}"/>`)
    } else {
      out.push(`<rect${paintWith(canvas, "fill", highlight, area)}${rectAttributes(area)}/>`)
    }
  }
  for (const piece of line.pieces) {
    const { effects, link } = piece.style.font.look
    const drawn = yield* drawPiece(canvas, piece, { x, baseline, wordSpacing: line.wordSpacing, box, turned, warp })
    const marked = `${drawn}${marksOf(canvas, piece, x, baseline, box, turned, warp)}`
    if (marked === "") continue
    const area = { x: x + piece.x, y: top, width: piece.width, height }
    const shownText = hasEffects(effects) ? withEffects(canvas, marked, effects, area, turned) : marked
    out.push(link === undefined ? shownText : `<a href="${escaped(link)}">${shownText}</a>`)
  }
  return Arr.join(out, "")
})

/** The room for text in a shape, inside its insets: `width` along the lines and `height` across them. */
export const roomFor = (body: TextBody, box: Rect): Rect => {
  const { bottom, left, right, top } = body.insets
  // Insets taller than the shape leave less than no room, which text in the middle is still in the middle of
  const inner = {
    x: box.x + left,
    y: box.y + top,
    width: box.width - left - right,
    height: box.height - top - bottom
  }
  return isTurned(body.direction) ? { ...inner, width: inner.height, height: inner.width } : inner
}

/** Draws text in a box, `turned` being how far it is turned on the slide, in degrees. */
export const drawText = (
  canvas: Canvas,
  body: TextBody,
  box: Rect,
  turned: number
): Effect.Effect<string, OfficeError> =>
  Effect.gen(function*() {
    const room = roomFor(body, box)
    const laid = layoutText(body, room.width, room.height)
    if (laid.lines.length === 0) return ""
    const { direction } = body
    const free = room.height - laid.height
    const down = body.anchor === "middle" ? free / 2 : body.anchor === "bottom" ? free : 0
    // Text wider than its shape stands out on both sides when it is in the middle
    const along = body.centered && body.columns <= 1
      ? Math.max(0, (room.width - laid.width) / 2) * (body.paragraphs[0]?.align === "left" ? 1 : 0)
      : 0
    const fromLeft = direction === "downFromLeft" || direction === "stacked"
    const area = { x: 0, y: 0, width: Math.max(0, room.width), height: Math.max(0, room.height) }
    const warpMinX = Arr.reduce(laid.lines, Number.POSITIVE_INFINITY, (min, one) => Math.min(min, one.x + along))
    const warpMaxX = Arr.reduce(
      laid.lines,
      Number.NEGATIVE_INFINITY,
      (max, one) => Math.max(max, one.x + along + one.line.width)
    )
    const warpMinY = Arr.reduce(
      laid.lines,
      Number.POSITIVE_INFINITY,
      (min, one) => Math.min(min, fromLeft ? room.height - down - one.top - one.height : down + one.top)
    )
    const warpMaxY = Arr.reduce(
      laid.lines,
      Number.NEGATIVE_INFINITY,
      (max, one) => Math.max(max, (fromLeft ? room.height - down - one.top - one.height : down + one.top) + one.height)
    )
    const warp = body.warp === undefined
      ? undefined
      : makeWarpMap(
        body.warp,
        {
          x: warpMinX,
          y: warpMinY,
          width: Math.max(1, warpMaxX - warpMinX),
          height: Math.max(1, warpMaxY - warpMinY)
        },
        area
      )
    const out: Array<string> = []
    for (const { baseline, bullet, height, line, top, x } of laid.lines) {
      // Lines that run down and start on the left stack the other way
      const lineTop = fromLeft ? room.height - down - top - height : down + top
      const lineBase = lineTop + (fromLeft ? height - baseline : baseline)
      if (bullet?._tag === "Picture") {
        const drawn = pictureMarkup(canvas, bullet.picture, {
          ...bullet.box,
          x: bullet.box.x + along,
          y: lineBase - bullet.box.height
        })
        out.push(drawn)
      } else if (bullet !== undefined) {
        const place = { x: bullet.x + along, top: lineTop, height, baseline: lineBase }
        const drawn = yield* drawLine(canvas, bullet.line, place, area, turned, warp)
        out.push(drawn)
      }
      const place = { x: x + along, top: lineTop, height, baseline: lineBase }
      const drawn = yield* drawLine(canvas, line, place, area, turned, warp)
      out.push(drawn)
    }
    const markup = Arr.join(out, "")
    if (markup === "") return ""
    const { x, y } = room
    const matrix: Matrix = direction === "across"
      ? [1, 0, 0, 1, x, y]
      : direction === "left"
      ? [0, -1, 1, 0, x, y + room.width]
      : [0, 1, -1, 0, x + room.height, y]
    return `<g transform="${matrixText(matrix)}">${markup}</g>`
  })
