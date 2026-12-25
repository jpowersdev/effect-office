/**
 * What drawings are put together with as SVG: numbers, attributes, and the gradients, patterns and
 * filters that shapes share.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { pipe } from "effect/Function"
import * as Str from "effect/String"
import type { Color } from "../colorGlyphs/paint.ts"
import { fillOf, hexColor, type MarkupWriter, markupWriter, nameFor, pathData, shown } from "../colorGlyphs/svgPaint.ts"
import type { Matrix } from "../render/geometry.ts"

export { fillOf, hexColor, pathData, shown }

export interface Rect {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

/** Text as an attribute or the contents of an element. */
export const escaped = (text: string): string =>
  pipe(
    text,
    // XML has no place for most control characters
    // oxlint-disable-next-line no-control-regex
    Str.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, ""),
    Str.replaceAll("&", "&amp;"),
    Str.replaceAll("<", "&lt;"),
    Str.replaceAll(">", "&gt;"),
    Str.replaceAll("\"", "&quot;")
  )

export const rectAttributes = ({ height, width, x, y }: Rect): string =>
  ` x="${shown(x)}" y="${shown(y)}" width="${shown(width)}" height="${shown(height)}"`

export const matrixText = (matrix: Matrix): string =>
  `matrix(${Arr.join(Arr.map(matrix, (value, i) => shown(value, i < 4 ? 6 : 3)), " ")})`

export interface Canvas {
  /** Keeps a definition once, and returns the id it goes by. */
  readonly define: (element: string, attributes: string, content: string) => string
  /** Writes glyphs in color, with definitions of their own. */
  readonly glyphs: MarkupWriter
  /** Says what could not be drawn as the file means it. */
  readonly problem: (message: string) => void
  readonly definitions: () => string
  readonly problems: () => ReadonlyArray<string>
}

export const makeCanvas = (): Canvas => {
  const definitions = new Map<string, string>()
  const problems = new Set<string>()
  const glyphs = markupWriter()
  return {
    define: (element, attributes, content) => {
      const id = nameFor(`${element}${attributes}${content}`)
      definitions.set(id, `<${element} id="${id}"${attributes}>${content}</${element}>`)
      return id
    },
    glyphs,
    problem: (message) => problems.add(message),
    definitions: () => {
      const own = definitions.size === 0 ? "" : `<defs>${Arr.join([...definitions.values()], "")}</defs>`
      return `${own}${glyphs.definitions()}`
    },
    problems: () => [...problems]
  }
}

export const opacityOf = (name: string, { alpha }: Color): string => alpha < 1 ? ` ${name}="${shown(alpha, 4)}"` : ""
