/**
 * Draws tables: the style they name, their merged cells, and rows that grow with their text.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Equal from "effect/Equal"
import * as Num from "effect/Number"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import { Path } from "../render/geometry.ts"
import { child, childrenNamed, descend, el, elements } from "../xml.ts"
import { colorIn } from "./drawingColor.ts"
import { type DrawingContext, fillIn, isOn, points, readLine, referredFill, referredLine } from "./drawingStyle.ts"
import { forAllLevels, readText, type TextContext } from "./drawingText.ts"
import { type Fill, paintWith } from "./fill.ts"
import { type Line, strokeMarkup } from "./line.ts"
import { rectAttributes } from "./svgCanvas.ts"
import { drawText, isTurned, layoutText, roomFor, type TextBody } from "./textBody.ts"

interface Cell {
  readonly element: Xml.Element
  readonly row: number
  readonly column: number
  readonly rows: number
  readonly columns: number
}

/** A part of a table style that a cell takes, and the cells it covers. */
interface StylePart {
  readonly element: Xml.Element
  readonly from: readonly [row: number, column: number]
  /** The last row and column. */
  readonly to: readonly [row: number, column: number]
}

type Side = "left" | "right" | "top" | "bottom"

const count = (value: string | undefined): number => {
  const read = Number(value ?? 1)
  return Number.isInteger(read) && read > 0 ? read : 1
}

const sum = (sizes: ReadonlyArray<number>, from: number, to: number): number => Num.sumAll(sizes.slice(from, to))

/** Draws a table with its corner at 0, 0. `style` is what the file or PowerPoint has for its style. */
export const drawTable = Effect.fnUntraced(function*(
  table: Xml.Element,
  style: Xml.Element | undefined,
  lists: ReadonlyArray<Xml.Element | undefined>,
  context: TextContext
) {
  const { drawing } = context
  const { canvas, scheme } = drawing
  const widths = Arr.map(
    childrenNamed(child(table, "a:tblGrid") ?? el("a:tblGrid"), "a:gridCol"),
    (column) => points(column.attributes.w) ?? 0
  )
  const rowElements = childrenNamed(table, "a:tr")
  const [rowCount, columnCount] = [rowElements.length, widths.length]
  const cells = Arr.flatMap(
    rowElements,
    (row, r) =>
      Arr.flatMap(childrenNamed(row, "a:tc"), (element, c): ReadonlyArray<Cell> => {
        const { gridSpan, hMerge, rowSpan, vMerge } = element.attributes
        if (isOn(hMerge) === true || isOn(vMerge) === true || c >= columnCount) return []
        return [{
          element,
          row: r,
          column: c,
          rows: Math.min(count(rowSpan), rowCount - r),
          columns: Math.min(count(gridSpan), columnCount - c)
        }]
      })
  )

  const properties = child(table, "a:tblPr")
  const has = (name: string): boolean => isOn(properties?.attributes[name]) ?? false
  const rightToLeft = has("rtl")
  const part = (name: string): Xml.Element | undefined => child(style, `a:${name}`)
  const [first, last] = [has("firstRow") ? 1 : 0, has("lastRow") ? 1 : 0]
  const [firstColumn, lastColumn] = [has("firstCol") ? 1 : 0, has("lastCol") ? 1 : 0]

  /** The parts of the style that a cell takes, the strongest first. */
  const partsOf = ({ column, row }: Cell): ReadonlyArray<StylePart> => {
    const [bottom, right] = [rowCount - 1, columnCount - 1]
    const isTop = first === 1 && row === 0
    const isBottom = last === 1 && row === bottom
    const isLeft = firstColumn === 1 && column === 0
    const isRight = lastColumn === 1 && column === right
    const here = [row, column] as const
    const out: Array<StylePart> = []
    const add = (name: string, from: readonly [number, number], to: readonly [number, number]) => {
      const element = part(name)
      if (element !== undefined) out.push({ element, from, to })
    }
    if (isTop && isLeft) add("nwCell", here, here)
    if (isTop && isRight) add("neCell", here, here)
    if (isBottom && isLeft) add("swCell", here, here)
    if (isBottom && isRight) add("seCell", here, here)
    if (isTop) add("firstRow", [0, 0], [0, right])
    if (isBottom) add("lastRow", [bottom, 0], [bottom, right])
    if (isLeft) add("firstCol", [0, 0], [bottom, 0])
    if (isRight) add("lastCol", [0, right], [bottom, right])
    if (has("bandRow") && !isTop && !isBottom) {
      add((row - first) % 2 === 0 ? "band1H" : "band2H", [row, 0], [row, right])
    }
    if (has("bandCol") && !isLeft && !isRight) {
      add((column - firstColumn) % 2 === 0 ? "band1V" : "band2V", [0, column], [bottom, column])
    }
    add("wholeTbl", [0, 0], [bottom, right])
    return out
  }

  const partFill = ({ element }: StylePart, look: DrawingContext): Fill | undefined => {
    const cell = child(element, "a:tcStyle")
    return fillIn(child(cell, "a:fill"), look) ?? referredFill(child(cell, "a:fillRef"), look)
  }

  const textList = ({ element }: StylePart): Xml.Element | undefined => {
    const text = child(element, "a:tcTxStyle")
    if (text === undefined) return undefined
    const colors = Arr.filter(elements(text), ({ name }) => name !== "a:fontRef" && name !== "a:font")
    const reference = child(text, "a:fontRef")
    const typeface = descend(text, "a:font", "a:latin")?.attributes.typeface ??
      (reference?.attributes.idx === "major" ? "+mj-lt" : reference?.attributes.idx === "minor" ? "+mn-lt" : undefined)
    const { b, i } = text.attributes
    return forAllLevels(el("a:rPr", {
      ...(b === "on" || b === "off" ? { b: b === "on" ? "1" : "0" } : {}),
      ...(i === "on" || i === "off" ? { i: i === "on" ? "1" : "0" } : {})
    }, [
      ...(colorIn(el("a:solidFill", {}, colors), scheme) === undefined ? [] : [el("a:solidFill", {}, colors)]),
      ...(typeface === undefined ? [] : [el("a:latin", { typeface })])
    ]))
  }

  const read: Array<{ readonly cell: Cell; readonly body: TextBody; readonly parts: ReadonlyArray<StylePart> }> = []
  const heights = Arr.map(rowElements, (row) => points(row.attributes.h) ?? 0)
  /** How tall a cell has to be for its text. */
  const needed = ({ columns, column }: Cell, body: TextBody): number => {
    const { bottom, top } = body.insets
    if (isTurned(body.direction)) return 0
    const room = roomFor(body, { x: 0, y: 0, width: sum(widths, column, column + columns), height: 1e6 })
    return layoutText(body, room.width, Infinity).height + top + bottom
  }
  for (const cell of cells) {
    const { element } = cell
    const own = child(element, "a:tcPr")?.attributes ?? {}
    const { anchor, anchorCtr, marB, marL, marR, marT, vert } = own
    const box = el(
      "a:bodyPr",
      Record.filter({
        lIns: marL,
        rIns: marR,
        tIns: marT,
        bIns: marB,
        anchor,
        anchorCtr,
        vert
      }, Predicate.isNotUndefined)
    )
    const parts = partsOf(cell)
    const text = child(element, "a:txBody") ?? el("a:txBody", {}, [el("a:p")])
    const body = yield* readText(
      // What a cell says of itself counts, not what its text says of its box
      { ...text, children: Arr.filter(elements(text), ({ name }) => name !== "a:bodyPr") },
      { lists: [...Arr.map(parts, textList), ...lists], bodies: [box] },
      context
    )
    read.push({ cell, body, parts })
    if (cell.rows === 1) heights[cell.row] = Math.max(heights[cell.row]!, needed(cell, body))
  }
  for (const { body, cell } of read) {
    if (cell.rows === 1) continue
    const missing = needed(cell, body) - sum(heights, cell.row, cell.row + cell.rows)
    if (missing > 0) heights[cell.row + cell.rows - 1]! += missing
  }

  const [width, height] = [sum(widths, 0, columnCount), sum(heights, 0, rowCount)]
  const boxOf = ({ column, columns, row, rows }: Cell) => {
    const wide = sum(widths, column, column + columns)
    const left = sum(widths, 0, column)
    return {
      x: rightToLeft ? width - left - wide : left,
      y: sum(heights, 0, row),
      width: wide,
      height: sum(heights, row, row + rows)
    }
  }

  const fills: Array<string> = []
  const texts: Array<string> = []
  const background = child(style, "a:tblBg")
  const behind = fillIn(properties, drawing) ?? fillIn(child(background, "a:fill"), drawing) ??
    referredFill(child(background, "a:fillRef"), drawing)
  if (behind !== undefined && behind._tag !== "None") {
    const box = { x: 0, y: 0, width, height }
    fills.push(`<rect${paintWith(canvas, "fill", behind, box)}${rectAttributes(box)}/>`)
  }

  /** The line on each edge of the grid, by where it is, with how strong what asks for it is. */
  const edges = new Map<string, { readonly strength: number; readonly line: Line | undefined }>()
  const across = (row: number, column: number): string => `h ${row} ${column}`
  const downward = (row: number, column: number): string => `v ${row} ${column}`
  const setEdge = (key: string, strength: number, line: Line | undefined) => {
    const known = edges.get(key)
    const wins = known === undefined || strength < known.strength ||
      (strength === known.strength && line !== undefined)
    if (wins) edges.set(key, { strength, line })
  }
  const ownNames = { left: "a:lnL", right: "a:lnR", top: "a:lnT", bottom: "a:lnB" } as const

  for (const { body, cell, parts } of read) {
    const { column, columns, element, row, rows } = cell
    const box = boxOf(cell)
    const own = child(element, "a:tcPr")
    const fill = Arr.reduce(
      parts,
      fillIn(own, drawing),
      (found, one) => found ?? partFill(one, drawing)
    )
    if (fill !== undefined && fill._tag !== "None") {
      fills.push(`<rect${paintWith(canvas, "fill", fill, box)}${rectAttributes(box)}/>`)
    }
    const edgeFor = (side: Side): { readonly strength: number; readonly line: Line | undefined } | undefined => {
      const given = child(own, ownNames[side])
      if (given !== undefined && elements(given).length > 0) {
        return { strength: 0, line: readLine([{ element: given, context: drawing }]) }
      }
      const isLevel = side === "top" || side === "bottom"
      for (const [i, { element: styled, from, to }] of parts.entries()) {
        const isEnd = side === "top"
          ? row <= from[0]
          : side === "bottom"
          ? row + rows - 1 >= to[0]
          : side === "left"
          ? column <= from[1]
          : column + columns - 1 >= to[1]
        const border = descend(
          styled,
          "a:tcStyle",
          "a:tcBdr",
          `a:${isEnd ? side : isLevel ? "insideH" : "insideV"}`
        )
        if (border === undefined) continue
        const reference = child(border, "a:lnRef")
        const plain = child(border, "a:ln")
        const line = plain !== undefined
          ? readLine([{ element: plain, context: drawing }])
          : readLine([referredLine(reference, drawing)])
        return { strength: i + 1, line }
      }
      return undefined
    }
    for (const side of ["left", "right", "top", "bottom"] as const) {
      const edge = edgeFor(side)
      if (edge === undefined) continue
      if (side === "top" || side === "bottom") {
        for (let c = column; c < column + columns; c++) {
          setEdge(across(side === "top" ? row : row + rows, c), edge.strength, edge.line)
        }
      } else {
        for (let r = row; r < row + rows; r++) {
          setEdge(downward(r, side === "left" ? column : column + columns), edge.strength, edge.line)
        }
      }
    }
    for (const [name, up] of [["a:lnTlToBr", false], ["a:lnBlToTr", true]] as const) {
      const line = readLine([{ element: child(own, name), context: drawing }])
      if (line === undefined) continue
      const path = new Path()
      path.move(box.x, up ? box.y + box.height : box.y)
      path.line(box.x + box.width, up ? box.y : box.y + box.height)
      texts.push(strokeMarkup(canvas, path, line, box, 0))
    }
    const shown = yield* drawText(canvas, body, box, 0)
    texts.push(shown)
  }

  // Edges in a row with the same line are one line, so that dashes and ends come out right
  const lines: Array<string> = []
  const same = (a: Line | undefined, b: Line | undefined) => Equal.equals(a, b)
  const whole = { x: 0, y: 0, width, height }
  const trace = (key: (i: number) => string, steps: number, place: (from: number, to: number) => Path) => {
    let from = 0
    while (from < steps) {
      const line = edges.get(key(from))?.line
      let to = from + 1
      while (to < steps && same(edges.get(key(to))?.line, line)) to++
      if (line !== undefined) lines.push(strokeMarkup(canvas, place(from, to), line, whole, 0))
      from = to
    }
  }
  const segment = (x0: number, y0: number, x1: number, y1: number): Path => {
    const path = new Path()
    path.move(rightToLeft ? width - x0 : x0, y0)
    path.line(rightToLeft ? width - x1 : x1, y1)
    return path
  }
  for (let r = 0; r <= rowCount; r++) {
    const y = sum(heights, 0, r)
    trace((c) => across(r, c), columnCount, (from, to) => segment(sum(widths, 0, from), y, sum(widths, 0, to), y))
  }
  for (let c = 0; c <= columnCount; c++) {
    const x = sum(widths, 0, c)
    trace((r) => downward(r, c), rowCount, (from, to) => segment(x, sum(heights, 0, from), x, sum(heights, 0, to)))
  }
  return { markup: Arr.join([...fills, ...lines, ...texts], ""), width, height }
})
