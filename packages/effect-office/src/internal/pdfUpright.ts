/**
 * Reading vertical text: finds letters that stand upright one below the other, as programs draw
 * vertical text with ordinary fonts, and what is written across a vertical line in the space of a
 * letter, such as the two digits of a day, and makes them letters of that line.
 *
 * Glyphs of a vertical line are described as if the line lay on its side: "up" is to the right of
 * the page, and the baseline is left of the middle by as much as it is under the middle of letters.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { Glyph } from "./pdfText.ts"
import { orientationOf } from "./shaping/orientation.ts"

type Point = readonly [x: number, y: number]

const lengthOf = ([x, y]: Point): number => Math.hypot(x, y)
const dot = (a: Point, b: Point): number => a[0] * b[0] + a[1] * b[1]

const upOf = (glyph: Glyph): Point => {
  const length = lengthOf([glyph.upX, glyph.upY])
  return length === 0 ? [0, 1] : [glyph.upX / length, glyph.upY / length]
}
/** The way the line of a glyph goes, a quarter turn to the right of up. */
const alongOf = ([x, y]: Point): Point => [y, -x]

/** How far the middle of a font's letters is above the baseline, for a glyph in it. */
const middleOf = ({ font, size }: Glyph): number => (font.ascent + font.descent) / 2 * size

const isDown = ({ font }: Glyph): boolean => font.glyphs._tag === "Composite" && font.glyphs.vertical !== undefined

const from = ([x, y]: Point, [ux, uy]: Point, by: number): Point => [x + ux * by, y + uy * by]

/** Whether two glyphs drawn after each other are side by side on one baseline. */
const isBeside = (a: Glyph, b: Glyph): boolean => {
  const up = upOf(a)
  const step: Point = [b.x - a.endX, b.y - a.endY]
  return !isDown(b) && dot(up, upOf(b)) > 0.99 && Math.abs(dot(step, up)) < a.size * 0.1 &&
    Math.abs(dot(step, alongOf(up))) < a.size * 0.3
}

/** Whether a glyph is a letter that stands upright in vertical text, in a font for text across the page. */
const standsUpright = (glyph: Glyph): boolean =>
  !isDown(glyph) && Option.exists(Str.codePointAt(glyph.text, 0), (code) => orientationOf(code) !== "sideways")

const centerOf = (glyph: Glyph): Point =>
  from([(glyph.x + glyph.endX) / 2, (glyph.y + glyph.endY) / 2], upOf(glyph), middleOf(glyph))

/**
 * Whether a glyph is drawn right below another, closer than lines across the page are. The two are
 * then letters of a vertical line.
 */
const isBelow = (above: Glyph, below: Glyph): boolean => {
  const up = upOf(above)
  const [a, b] = [centerOf(above), centerOf(below)]
  const step: Point = [b[0] - a[0], b[1] - a[1]]
  const size = Math.max(above.size, below.size)
  const down = -dot(step, up)
  return dot(up, upOf(below)) > 0.99 && Math.abs(dot(step, alongOf(up))) < size * 0.2 &&
    down > size * 0.5 && down < size * 1.15
}

/** An upright glyph around `center` as part of a vertical line, whose letters are `length` apart. */
const turned = (glyph: Glyph, text: string, center: Point, lineUp: Point, length: number, spacing: number): Glyph => {
  const line = alongOf(lineUp)
  const [x, y] = from(from(center, lineUp, -middleOf(glyph)), line, -glyph.size / 2)
  const [endX, endY] = from([x, y], line, length)
  return { ...glyph, text, x, y, endX, endY, upX: lineUp[0] * glyph.size, upY: lineUp[1] * glyph.size, spacing }
}

/** Makes letters that stand one below the other vertical lines. */
const joinStacked = (glyphs: ReadonlyArray<Glyph>): ReadonlyArray<Glyph> => {
  // Letters with others beside them are of lines across the page
  const isAlone = (i: number): boolean =>
    standsUpright(glyphs[i]!) && (i === 0 || !isBeside(glyphs[i - 1]!, glyphs[i]!)) &&
    (i === glyphs.length - 1 || !isBeside(glyphs[i]!, glyphs[i + 1]!))
  const out: Array<Glyph> = []
  for (let start = 0; start < glyphs.length;) {
    let end = start + 1
    if (isAlone(start)) { while (end < glyphs.length && isAlone(end) && isBelow(glyphs[end - 1]!, glyphs[end]!)) end++ }
    const stack = glyphs.slice(start, end)
    if (stack.length === 1) out.push(stack[0]!)
    else {
      const lineUp = alongOf(upOf(stack[0]!))
      Arr.forEach(stack, (glyph, i) => {
        const center = centerOf(glyph)
        const next = stack[i + 1]
        // Space that was put between letters does not divide words
        const length = next === undefined ? glyph.size : Math.max(
          0,
          dot([centerOf(next)[0] - center[0], centerOf(next)[1] - center[1]], alongOf(lineUp)) +
            (glyph.size - next.size) / 2
        )
        out.push(turned(glyph, glyph.text, center, lineUp, length, 0))
      })
    }
    start = end
  }
  return out
}

/** The letter that glyphs written across a line make in it, if they follow or go before `other` there. */
const letterIn = (glyphs: ReadonlyArray<Glyph>, other: Glyph | undefined, follows: boolean): Glyph | undefined => {
  if (other === undefined) return undefined
  const first = glyphs[0]!
  const last = glyphs[glyphs.length - 1]!
  const up = upOf(first)
  const lineUp = upOf(other)
  const line = alongOf(lineUp)
  const { size } = other
  // The line goes down as the glyphs see it
  if (dot(line, up) > -0.99 || lengthOf([last.endX - first.x, last.endY - first.y]) > size * 1.3) return undefined
  const middle = from([(first.x + last.endX) / 2, (first.y + last.endY) / 2], up, middleOf(first))
  const end = from(follows ? [other.endX, other.endY] : [other.x, other.y], lineUp, middleOf(other))
  const step: Point = [middle[0] - end[0], middle[1] - end[1]]
  const along = dot(step, line) * (follows ? 1 : -1)
  if (Math.abs(dot(step, lineUp)) > size * 0.3 || along < size * 0.2 || along > size * 1.2) return undefined
  return turned(first, Arr.join(Arr.map(glyphs, (glyph) => glyph.text), ""), middle, lineUp, first.size, other.spacing)
}

/** Makes letters that stand upright in vertical lines part of them, on pages with vertical text. */
export const joinUpright = (drawn: ReadonlyArray<Glyph>): ReadonlyArray<Glyph> => {
  const glyphs = joinStacked(drawn)
  const isVertical = (glyph: Glyph, i: number): boolean => isDown(glyph) || glyph !== drawn[i]
  if (!Arr.some(glyphs, isVertical)) return glyphs
  const out: Array<Glyph> = []
  for (let start = 0; start < glyphs.length;) {
    let end = start + 1
    const isLetter = isVertical(glyphs[start]!, start)
    if (!isLetter) {
      while (end < glyphs.length && !isVertical(glyphs[end]!, end) && isBeside(glyphs[end - 1]!, glyphs[end]!)) end++
    }
    const group = glyphs.slice(start, end)
    // Letters on their side are drawn like this too, but follow the line as it goes
    const letter = isLetter
      ? undefined
      : letterIn(group, out[out.length - 1], true) ?? letterIn(group, glyphs[end], false)
    if (letter === undefined) { for (const glyph of group) out.push(glyph) }
    else out.push(letter)
    start = end
  }
  return out
}
