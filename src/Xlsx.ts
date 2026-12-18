/**
 * Create and edit Excel workbooks.
 *
 * A `Workbook` is an immutable value and every edit returns a new one. Cells are
 * edited by address, and rows can be read and written through a `Schema` that
 * names the columns.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Csv from "effect/encoding/Csv"
import type * as Xml from "effect/encoding/Xml"
import { dual } from "effect/Function"
import * as Option from "effect/Option"
import type * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as SchemaIssue from "effect/SchemaIssue"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import {
  columnName,
  formatAddress,
  fromSerial,
  isDateFormat,
  parseAddress,
  parseColumn,
  toSerial
} from "./internal/cells.ts"
import { makeFile, openFile } from "./internal/file.ts"
import {
  child,
  childrenNamed,
  el,
  elements,
  ownText,
  updateChild,
  withAttributes,
  withChildren
} from "./internal/xml.ts"
import { NotFound, OfficeError, Unsupported } from "./OfficeError.ts"
import * as Opc from "./Opc.ts"

// -- models -----------------------------------------------------------------

/**
 * An Excel workbook.
 *
 * **Details**
 *
 * `main` is the path of the part that lists the sheets, usually `xl/workbook.xml`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Workbook extends Pipeable.Pipeable {
  readonly _tag: "Workbook"
  readonly package: Opc.Package
  readonly main: string
}

/**
 * Error value of a cell, such as `#REF!`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface CellError {
  readonly _tag: "CellError"
  readonly code: string
}

/**
 * Value of a cell that is not empty.
 *
 * **Details**
 *
 * Excel's dates have no time zone, and are read and written as UTC.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Value = string | number | boolean | DateTime.Utc | CellError

/**
 * Formula to put in a cell.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Formula {
  readonly _tag: "Formula"
  readonly formula: string
}

/**
 * Thin border colors on the sides of a cell, in hex RGB.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface CellBorder {
  readonly top?: string | undefined
  readonly bottom?: string | undefined
  readonly left?: string | undefined
  readonly right?: string | undefined
}

/**
 * Formatting of a cell.
 *
 * **Details**
 *
 * `color` and `fill` are hex RGB strings, such as `"0F172A"`. `size` is in points.
 * `format` is an Excel number format, such as `"0.0%"`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface CellStyle {
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly size?: number | undefined
  readonly color?: string | undefined
  readonly fill?: string | undefined
  readonly align?: "left" | "center" | "right" | undefined
  readonly border?: CellBorder | undefined
  readonly format?: string | undefined
}

/**
 * Content to put in a cell with a format of its own.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Styled extends CellStyle {
  readonly _tag: "Styled"
  readonly content: Value | Formula | null
}

/**
 * Content to put in a cell, where `null` clears it.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Input = Value | Formula | Styled | null

/**
 * A cell that has a value or a formula.
 *
 * **Details**
 *
 * `value` is the result that was last calculated, and is `null` for a formula
 * that never was.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Cell {
  readonly address: string
  readonly value: Value | null
  readonly formula: string | undefined
}

/**
 * Creates a formula, such as `formula("SUM(B2:B9)")`.
 *
 * **Gotchas**
 *
 * The formula has no value until a spreadsheet program opens the file.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const formula = (formula: string): Formula => ({ _tag: "Formula", formula: Str.replace(/^=/, "")(formula) })

/**
 * Creates cell content with formatting.
 *
 * **Details**
 *
 * `format` is an Excel number format, such as `"0.0%"`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const styled = (content: Value | Formula | null, options: CellStyle): Styled => ({
  _tag: "Styled",
  content,
  ...options
})

// -- empty workbook ---------------------------------------------------------

const namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
const relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const sheetType = (name: string) => `application/vnd.openxmlformats-officedocument.spreadsheetml.${name}+xml`

const make = (pkg: Opc.Package, main: string): Workbook => makeFile("Workbook", pkg, main)

/**
 * A workbook without sheets.
 *
 * **Gotchas**
 *
 * Excel cannot open a workbook without sheets, so add one before encoding.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Workbook = make(
  Opc.addPart(Opc.empty, "", {
    path: "xl/workbook.xml",
    type: "officeDocument",
    contentType: sheetType("sheet.main"),
    xml: el("workbook", { xmlns: namespace }, [el("sheets")])
  }),
  "xl/workbook.xml"
)

// -- sheets -----------------------------------------------------------------

const root = (workbook: Workbook): Xml.Element => Opc.getXml(workbook.package, workbook.main)!

const sheetElements = (workbook: Workbook): ReadonlyArray<Xml.Element> => {
  const sheets = child(root(workbook), "sheets")
  return sheets === undefined ? [] : childrenNamed(sheets, "sheet")
}

/**
 * Lists the names of the sheets, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const sheetNames = (workbook: Workbook): ReadonlyArray<string> =>
  workbook.pipe(sheetElements, Arr.map((sheet) => sheet.attributes.name ?? ""))

// The prefix of `r:id` is the producer's choice
const relationshipId = (element: Xml.Element): string | undefined =>
  Arr.filter(Record.toEntries(element.attributes), ([name]) => Str.endsWith(":id")(name))[0]?.[1]

const isNamed = (name: string) => (other: string): boolean => Str.toLowerCase(other) === Str.toLowerCase(name)

interface Sheet {
  readonly path: string
  readonly xml: Xml.Element
}

const findSheet = (workbook: Workbook, name: string): Result.Result<Sheet, OfficeError> => {
  const sheet = workbook.pipe(sheetElements, Arr.filter((sheet) => isNamed(name)(sheet.attributes.name ?? "")))[0]
  const id = sheet === undefined ? undefined : relationshipId(sheet)
  const path = Arr.filter(Opc.relationships(workbook.package, workbook.main), (rel) => rel.id === id)[0]?.path
  const xml = path === undefined ? undefined : Opc.getXml(workbook.package, path)
  if (path !== undefined && xml !== undefined) return Result.succeed({ path, xml })
  const message = sheet === undefined
    ? `There is no sheet "${name}", only: ${workbook.pipe(sheetNames, Arr.join(", "))}`
    : `"${name}" is not a sheet of cells`
  return Result.fail(OfficeError.make({ reason: NotFound.make({ message }) }))
}

/** For the functions that cannot fail. */
const getSheet = (workbook: Workbook, name: string): Sheet => Result.getOrThrow(findSheet(workbook, name))

/**
 * Adds a sheet after the others, with rows starting at `A1`.
 *
 * **Gotchas**
 *
 * Throws when the name is taken, or is one that Excel does not allow.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const addSheet: {
  (name: string, rows: ReadonlyArray<ReadonlyArray<Input>>): (self: Workbook) => Workbook
  (self: Workbook, name: string, rows: ReadonlyArray<ReadonlyArray<Input>>): Workbook
} = dual(3, (self: Workbook, name: string, rows: ReadonlyArray<ReadonlyArray<Input>>): Workbook => {
  const taken = self.pipe(sheetNames, Arr.some(isNamed(name)))
  if (taken || !/^(?!')[^[\]:*?/\\]{1,31}(?<!')$/.test(name)) {
    const message = taken ? `There already is a sheet "${name}"` : `Excel does not allow the sheet name "${name}"`
    throw OfficeError.make({ reason: Unsupported.make({ message }) })
  }
  const path = Opc.freePath(self.package, "xl/worksheets/sheet")
  const pkg = Opc.addPart(self.package, self.main, {
    path,
    type: "worksheet",
    contentType: sheetType("worksheet"),
    // Quick Look leaves out rows when a sheet has no default height
    xml: el("worksheet", { xmlns: namespace }, [el("sheetFormatPr", { defaultRowHeight: "15" }), el("sheetData")])
  })
  const id = Arr.filter(Opc.relationships(pkg, self.main), (rel) => rel.path === path)[0]!.id
  const sheetId =
    self.pipe(sheetElements, Arr.reduce(0, (max, sheet) => Math.max(max, Number(sheet.attributes.sheetId)))) + 1
  const sheet = el("sheet", { name, sheetId: String(sheetId), "r:id": id, "xmlns:r": relationships })
  const main = updateChild(root(self), "sheets", [], (sheets) => {
    const parent = sheets ?? el("sheets")
    return withChildren(parent, [...parent.children, sheet])
  })
  return appendRows(make(Opc.setXml(pkg, self.main, main), self.main), name, rows)
})

// -- reading ----------------------------------------------------------------

interface Position {
  readonly index: number
  readonly element: Xml.Element
}

/** Rows and cells can leave out their position, which then follows the one before. */
const positions = (
  parent: Xml.Element | undefined,
  name: string,
  parse: (reference: string) => number
): ReadonlyArray<Position> => {
  if (parent === undefined) return []
  let index = 0
  return Arr.map(childrenNamed(parent, name), (element) => {
    index = element.attributes.r === undefined ? index + 1 : parse(element.attributes.r)
    return { index, element }
  })
}

const rowsOf = (sheet: Xml.Element) => positions(child(sheet, "sheetData"), "row", Number)

const cellsOf = (row: Xml.Element) => positions(row, "c", (reference) => parseAddress(reference).column)

interface Reader {
  readonly strings: ReadonlyArray<string>
  readonly dateStyles: ReadonlySet<number>
  readonly date1904: boolean
}

const relatedXml = (workbook: Workbook, type: string): Xml.Element | undefined => {
  const path = Opc.related(workbook.package, workbook.main, type)[0]
  return path === undefined ? undefined : Opc.getXml(workbook.package, path)
}

// Rich text is split into runs; phonetic hints (rPh) are not part of the text
const stringOf = (item: Xml.Element | undefined): string =>
  item === undefined ? "" : Arr.join(
    Arr.map(
      elements(item),
      (node) => node.name === "t" ? ownText(node) : node.name === "r" ? ownText(child(node, "t")) : ""
    ),
    ""
  )

const isDate1904 = (workbook: Workbook): boolean => {
  const value = child(root(workbook), "workbookPr")?.attributes.date1904
  return value === "1" || value === "true"
}

const makeReader = (workbook: Workbook): Reader => {
  const strings = relatedXml(workbook, "sharedStrings")
  const styles = relatedXml(workbook, "styles")
  const codes = new Map(Arr.map(elements(child(styles, "numFmts") ?? el("numFmts")), (format) => [
    Number(format.attributes.numFmtId),
    format.attributes.formatCode
  ]))
  const dateStyles = new Set<number>()
  for (const [index, xf] of elements(child(styles, "cellXfs") ?? el("cellXfs")).entries()) {
    const id = Number(xf.attributes.numFmtId ?? 0)
    if (isDateFormat(id, codes.get(id))) dateStyles.add(index)
  }
  return {
    strings: strings === undefined ? [] : Arr.map(childrenNamed(strings, "si"), stringOf),
    dateStyles,
    date1904: isDate1904(workbook)
  }
}

const readValue = (reader: Reader, cell: Xml.Element): Value | null => {
  if (cell.attributes.t === "inlineStr") return stringOf(child(cell, "is"))
  const value = child(cell, "v")
  if (value === undefined) return null
  const raw = ownText(value)
  switch (cell.attributes.t) {
    case "s":
      return reader.strings[Number(raw)] ?? ""
    case "str":
      return raw
    case "b":
      return raw === "1" || raw === "true"
    case "e":
      return { _tag: "CellError", code: raw }
    case "d":
      return DateTime.makeUnsafe(raw).pipe(DateTime.toUtc)
    default: {
      const number = Number(raw)
      return reader.dateStyles.has(Number(cell.attributes.s ?? 0))
        ? DateTime.makeUnsafe(fromSerial(number, reader.date1904))
        : number
    }
  }
}

/**
 * Lists the cells of a sheet that have a value or a formula, by row and then column.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const cells: {
  (sheet: string): (self: Workbook) => ReadonlyArray<Cell>
  (self: Workbook, sheet: string): ReadonlyArray<Cell>
} = dual(2, (self: Workbook, sheet: string): ReadonlyArray<Cell> => {
  const { xml } = getSheet(self, sheet)
  const reader = makeReader(self)
  return Arr.flatMap(rowsOf(xml), (row) =>
    Arr.flatMap(cellsOf(row.element), ({ element, index }) => {
      const value = readValue(reader, element)
      const formula = child(element, "f")
      return value === null && formula === undefined ? [] : [{
        address: formatAddress(index, row.index),
        value,
        formula: formula === undefined ? undefined : ownText(formula)
      }]
    }))
})

/**
 * Returns a cell, or `Option.none()` when it is empty.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, or the address is not that of a cell.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const cell: {
  (sheet: string, address: string): (self: Workbook) => Option.Option<Cell>
  (self: Workbook, sheet: string, address: string): Option.Option<Cell>
} = dual(3, (self: Workbook, sheet: string, address: string): Option.Option<Cell> => {
  const { column, row } = parseAddress(address)
  const name = formatAddress(column, row)
  return self.pipe(cells(sheet), Arr.findFirst((cell) => cell.address === name))
})

/**
 * Reads all rows of a sheet as a 2D array of cell values (`null` for empty
 * cells within a row).
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const rows: {
  (sheet: string): (self: Workbook) => ReadonlyArray<ReadonlyArray<Value | null>>
  (self: Workbook, sheet: string): ReadonlyArray<ReadonlyArray<Value | null>>
} = dual(2, (self: Workbook, sheet: string): ReadonlyArray<ReadonlyArray<Value | null>> => {
  const { xml } = getSheet(self, sheet)
  const reader = makeReader(self)
  const rawRows = rowsOf(xml)
  if (rawRows.length === 0) return []
  const maxRow = rawRows[rawRows.length - 1]!.index
  const grid: Array<Array<Value | null>> = Arr.makeBy(maxRow, () => [])
  for (const row of rawRows) {
    const out = grid[row.index - 1]!
    for (const { element, index } of cellsOf(row.element)) {
      const val = readValue(reader, element)
      while (out.length < index) out.push(null)
      out[index - 1] = val
    }
    while (out.length > 0 && out[out.length - 1] === null) out.pop()
  }
  while (grid.length > 0 && grid[grid.length - 1]!.length === 0) grid.pop()
  return grid
})

// -- styles -----------------------------------------------------------------

const list = (name: string, ...items: ReadonlyArray<Xml.Element>) => el(name, { count: String(items.length) }, items)

const plainXf = { numFmtId: "0", fontId: "0", fillId: "0", borderId: "0" }

const emptyStyles = el("styleSheet", { xmlns: namespace }, [
  list("fonts", el("font", {}, [el("sz", { val: "10" }), el("name", { val: "Arial" })])),
  // Excel reserves the first two fills
  list(
    "fills",
    el("fill", {}, [el("patternFill", { patternType: "none" })]),
    el("fill", {}, [el("patternFill", { patternType: "gray125" })])
  ),
  list("borders", el("border", {}, Arr.map(["left", "right", "top", "bottom", "diagonal"], (side) => el(side)))),
  list("cellStyleXfs", el("xf", plainXf)),
  list("cellXfs", el("xf", { ...plainXf, xfId: "0" })),
  list("cellStyles", el("cellStyle", { name: "Normal", xfId: "0", builtinId: "0" }))
])

const sameElement = (a: Xml.Element, b: Xml.Element): boolean => {
  const [left, right] = [Record.toEntries(a.attributes), Record.toEntries(b.attributes)]
  return a.name === b.name && left.length === right.length && a.children.length === b.children.length &&
    Arr.every(left, ([name, value]) => b.attributes[name] === value) &&
    Arr.every(a.children, (node, index) => {
      const other = b.children[index]!
      return typeof node === "string" || typeof other === "string" ? node === other : sameElement(node, other)
    })
}

/** Finds an item in one of the style lists, or adds it, and returns its index. */
const intern = (styles: Xml.Element, name: string, item: Xml.Element): readonly [Xml.Element, number] => {
  const items = elements(child(styles, name) ?? el(name))
  const found = Arr.findFirstIndex(items, (other) => sameElement(item, other))
  if (Option.isSome(found)) return [styles, found.value]
  return [updateChild(styles, name, [], () => list(name, ...items, item)), items.length]
}

const builtInFormats: { readonly [code: string]: number } = {
  General: 0,
  "0": 1,
  "0.00": 2,
  "#,##0": 3,
  "#,##0.00": 4,
  "0%": 9,
  "0.00%": 10
}

const ensureFormat = (styles: Xml.Element, code: string): readonly [Xml.Element, number] => {
  const builtIn = builtInFormats[code]
  if (builtIn !== undefined) return [styles, builtIn]
  const formats = elements(child(styles, "numFmts") ?? el("numFmts"))
  const found = Arr.filter(formats, (format) => format.attributes.formatCode === code)[0]
  if (found !== undefined) return [styles, Number(found.attributes.numFmtId)]
  // Ids below 164 belong to Excel
  const id = Arr.reduce(formats, 163, (max, format) => Math.max(max, Number(format.attributes.numFmtId))) + 1
  const next = el("numFmt", { numFmtId: String(id), formatCode: code })
  // Number formats come first in the schema
  const before = Arr.map(elements(styles), (node) => node.name)
  return [updateChild(styles, "numFmts", before, () => list("numFmts", ...formats, next)), id]
}

interface Format extends CellStyle {
  readonly date?: "date" | "dateTime" | undefined
}

const fontOrder: ReadonlyArray<string> = [
  "b",
  "i",
  "strike",
  "condense",
  "extend",
  "outline",
  "shadow",
  "u",
  "vertAlign",
  "sz",
  "color",
  "name",
  "family",
  "charset",
  "scheme"
]

const insertInOrder = (
  parent: Xml.Element,
  order: ReadonlyArray<string>,
  node: Xml.Element
): Xml.Element => {
  const rank = (name: string) => {
    const index = order.indexOf(name)
    return index === -1 ? order.length : index
  }
  const rest = Arr.filter(elements(parent), (child) => child.name !== node.name)
  const target = rank(node.name)
  const at = Arr.findFirstIndex(rest, (child) => rank(child.name) > target)
  const index = Option.getOrElse(at, () => rest.length)
  return withChildren(parent, [...Arr.take(rest, index), node, ...Arr.drop(rest, index)])
}

const borderSide = (side: "left" | "right" | "top" | "bottom" | "diagonal", color: string | undefined): Xml.Element =>
  color === undefined
    ? el(side)
    : el(side, { style: "thin" }, [el("color", { rgb: `FF${color}` })])

/** Derives a cell format from the one a cell already has. */
const ensureStyle = (workbook: Workbook, base: number, options: Format): readonly [Workbook, number] => {
  let index = base
  const pkg = Opc.updateRelated(workbook.package, workbook.main, {
    path: "xl/styles.xml",
    type: "styles",
    contentType: sheetType("styles"),
    initial: emptyStyles,
    update: (initial) => {
      let styles = initial
      let xf = elements(child(styles, "cellXfs") ?? el("cellXfs"))[base] ?? el("xf", { ...plainXf, xfId: "0" })
      if (
        options.bold === true ||
        options.italic === true ||
        options.size !== undefined ||
        options.color !== undefined
      ) {
        let font = elements(child(styles, "fonts") ?? el("fonts"))[Number(xf.attributes.fontId ?? 0)] ?? el("font")
        if (options.bold === true) font = insertInOrder(font, fontOrder, el("b"))
        if (options.italic === true) font = insertInOrder(font, fontOrder, el("i"))
        if (options.size !== undefined) font = insertInOrder(font, fontOrder, el("sz", { val: String(options.size) }))
        if (options.color !== undefined) {
          font = insertInOrder(font, fontOrder, el("color", { rgb: `FF${options.color}` }))
        }
        const [next, id] = intern(styles, "fonts", font)
        styles = next
        xf = withAttributes(xf, { fontId: String(id), applyFont: "1" })
      }
      if (options.fill !== undefined) {
        const fill = el("fill", {}, [
          el("patternFill", { patternType: "solid" }, [
            el("fgColor", { rgb: `FF${options.fill}` }),
            el("bgColor", { indexed: "64" })
          ])
        ])
        const [next, id] = intern(styles, "fills", fill)
        styles = next
        xf = withAttributes(xf, { fillId: String(id), applyFill: "1" })
      }
      if (options.border !== undefined) {
        const existing = elements(child(styles, "borders") ?? el("borders"))[Number(xf.attributes.borderId ?? 0)]
        const pick = (side: "left" | "right" | "top" | "bottom", color: string | undefined) =>
          color !== undefined ? borderSide(side, color) : child(existing, side) ?? el(side)
        const border = el("border", {}, [
          pick("left", options.border.left),
          pick("right", options.border.right),
          pick("top", options.border.top),
          pick("bottom", options.border.bottom),
          child(existing, "diagonal") ?? el("diagonal")
        ])
        const [next, id] = intern(styles, "borders", border)
        styles = next
        xf = withAttributes(xf, { borderId: String(id), applyBorder: "1" })
      }
      if (options.align !== undefined) {
        const current = child(xf, "alignment")
        const alignment = withAttributes(current ?? el("alignment"), { horizontal: options.align, vertical: "center" })
        xf = withAttributes(
          updateChild(xf, "alignment", ["protection", "extLst"], () => alignment),
          { applyAlignment: "1" }
        )
      }
      if (options.format !== undefined) {
        const [next, id] = ensureFormat(styles, options.format)
        styles = next
        xf = withAttributes(xf, { numFmtId: String(id), applyNumberFormat: "1" })
      } else if (options.date !== undefined) {
        // The built-in formats that follow the reader's locale
        xf = withAttributes(xf, { numFmtId: options.date === "date" ? "14" : "22", applyNumberFormat: "1" })
      }
      const [next, id] = intern(styles, "cellXfs", xf)
      index = id
      return next
    }
  })
  return [make(pkg, workbook.main), index]
}

// -- writing ----------------------------------------------------------------

const isStyled = (input: Input): input is Styled => Predicate.isTagged(input, "Styled")

const cellElement = (
  address: string,
  style: number,
  content: Value | Formula | null,
  date1904: boolean
): Xml.Element => {
  const cell = (attributes: { readonly [name: string]: string }, ...children: ReadonlyArray<Xml.Element>) =>
    el("c", { r: address, ...(style === 0 ? {} : { s: String(style) }), ...attributes }, children)
  const number = (value: number) => {
    if (!Number.isFinite(value)) {
      throw OfficeError.make({ reason: Unsupported.make({ message: `${address}: a cell cannot hold ${value}` }) })
    }
    return cell({}, el("v", {}, [String(value)]))
  }
  if (content === null) return cell({})
  if (typeof content === "string") {
    return cell(
      { t: "inlineStr" },
      el("is", {}, [el("t", /^\s|\s$/.test(content) ? { "xml:space": "preserve" } : {}, [content])])
    )
  }
  if (typeof content === "number") return number(content)
  if (typeof content === "boolean") return cell({ t: "b" }, el("v", {}, [content ? "1" : "0"]))
  if (DateTime.isDateTime(content)) return number(toSerial(DateTime.toEpochMillis(content), date1904))
  return content._tag === "Formula"
    ? cell({}, el("f", {}, [content.formula]))
    : cell({ t: "e" }, el("v", {}, [content.code]))
}

interface Write {
  readonly row: number
  readonly column: number
  readonly input: Input
  /** Style for a cell that does not exist yet. */
  readonly style?: number | undefined
}

const bySheetOrder = (a: Position, b: Position) => a.index - b.index

const writeCells = (self: Workbook, sheet: string, writes: ReadonlyArray<Write>): Workbook => {
  if (writes.length === 0) return self
  const { path, xml } = getSheet(self, sheet)
  const date1904 = isDate1904(self)
  const dateStyles = makeReader(self).dateStyles
  const rows = new Map(Arr.map(rowsOf(xml), (row) => [row.index, row.element]))
  const touched = new Map<number, Map<number, Xml.Element>>()
  let workbook = self
  let replacedFormula = false

  for (const { column, input, row, style } of writes) {
    let cells = touched.get(row)
    if (cells === undefined) {
      cells = new Map(Arr.map(cellsOf(rows.get(row) ?? el("row")), (cell) => [cell.index, cell.element]))
      touched.set(row, cells)
    }
    const address = formatAddress(column, row)
    const existing = cells.get(column)
    const oldFormula = child(existing, "f")
    if (oldFormula !== undefined) {
      // Other cells take their formula from this one, and would lose it
      if (oldFormula.attributes.ref !== undefined) {
        const message = `${sheet}!${address} holds a formula that it shares with ${oldFormula.attributes.ref}`
        throw OfficeError.make({ reason: Unsupported.make({ message }) })
      }
      replacedFormula = true
    }

    const options = isStyled(input) ? input : undefined
    const content = isStyled(input) ? input.content : input
    let id = existing === undefined ? style ?? 0 : Number(existing.attributes.s ?? 0)
    const date = DateTime.isDateTime(content) && options?.format === undefined && !dateStyles.has(id)
      ? DateTime.toEpochMillis(content) % 86_400_000 === 0 ? "date" : "dateTime"
      : undefined
    if (options !== undefined || date !== undefined) {
      const [next, styleId] = ensureStyle(workbook, id, {
        bold: options?.bold,
        italic: options?.italic,
        size: options?.size,
        color: options?.color,
        fill: options?.fill,
        align: options?.align,
        border: options?.border,
        format: options?.format,
        date
      })
      workbook = next
      id = styleId
    }
    cells.set(column, cellElement(address, id, content, date1904))
  }

  for (const [index, cells] of touched) {
    const sorted = Arr.map([...cells], ([index, element]) => ({ index, element })).sort(bySheetOrder)
    // `spans` is a hint about which columns the row uses
    const { spans: _, ...attributes } = rows.get(index)?.attributes ?? {}
    rows.set(index, el("row", { ...attributes, r: String(index) }, Arr.map(sorted, (cell) => cell.element)))
  }
  const sorted = Arr.map([...rows], ([index, element]) => ({ index, element })).sort(bySheetOrder)
  const data = updateChild(
    xml,
    "sheetData",
    [],
    (data) => withChildren(data ?? el("sheetData"), Arr.map(sorted, (row) => row.element))
  )
  // Optional, but some readers take it as the size of the sheet
  const next = updateChild(
    data,
    "dimension",
    ["sheetViews", "sheetFormatPr", "cols", "sheetData"],
    () => el("dimension", { ref: usedRange(Arr.map(sorted, (row) => row.element)) })
  )
  return recalculate(make(Opc.setXml(workbook.package, path, next), self.main), replacedFormula)
}

const usedRange = (rows: ReadonlyArray<Xml.Element>): string => {
  const filled = Arr.filter(rows, (row) => row.children.length > 0)
  let [left, right] = [Infinity, 0]
  for (const row of filled) {
    const cells = cellsOf(row)
    left = Math.min(left, cells[0]!.index)
    right = Math.max(right, cells[cells.length - 1]!.index)
  }
  const [top, bottom] = [filled[0], filled[filled.length - 1]]
  return top === undefined || bottom === undefined
    ? "A1"
    : `${formatAddress(left, Number(top.attributes.r))}:${formatAddress(right, Number(bottom.attributes.r))}`
}

/**
 * Asks Excel to recalculate when it opens the file, as cached results can be out
 * of date. The calculation chain lists every formula, and Excel reports a file as
 * damaged when one of them is gone, so it is removed and Excel builds it again.
 */
const recalculate = (workbook: Workbook, replacedFormula: boolean): Workbook => {
  const pkg = replacedFormula
    ? Opc.unlink(workbook.package, workbook.main, Opc.related(workbook.package, workbook.main, "calcChain"))
    : workbook.package
  const after = [
    "oleSize",
    "customWorkbookViews",
    "pivotCaches",
    "smartTagPr",
    "smartTagTypes",
    "webPublishing",
    "fileRecoveryPr",
    "webPublishObjects",
    "extLst"
  ]
  const xml = updateChild(
    root(workbook),
    "calcPr",
    after,
    (calc) =>
      calc?.attributes.fullCalcOnLoad === "1" ? calc : withAttributes(calc ?? el("calcPr"), { fullCalcOnLoad: "1" })
  )
  return make(Opc.setXml(pkg, workbook.main, xml), workbook.main)
}

/**
 * Sets cells by address, keeping the format that each cell already has.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, an address is not that of a cell, a number
 * is not finite, or a cell holds a formula that other cells share.
 *
 * **Example** (Setting cells)
 *
 * ```ts
 * import { Xlsx } from "@jpowersdev/effect-office"
 *
 * const workbook = Xlsx.empty.pipe(
 *   Xlsx.addSheet("Sales", [["Region", "Q4"], ["North", 120]]),
 *   Xlsx.setCells("Sales", { B2: 134, B3: Xlsx.formula("SUM(B2:B2)") })
 * )
 * ```
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setCells: {
  (sheet: string, cells: { readonly [address: string]: Input }): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, cells: { readonly [address: string]: Input }): Workbook
} = dual(
  3,
  (self: Workbook, sheet: string, cells: { readonly [address: string]: Input }): Workbook =>
    writeCells(
      self,
      sheet,
      Arr.map(Record.toEntries(cells), ([address, input]) => ({ ...parseAddress(address), input }))
    )
)

/**
 * Sets the widths of columns by column letter, in Excel character units.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, a column name is invalid, or a width is not
 * a positive finite number.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setColumns: {
  (sheet: string, widths: { readonly [column: string]: number }): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, widths: { readonly [column: string]: number }): Workbook
} = dual(3, (self: Workbook, sheet: string, widths: { readonly [column: string]: number }): Workbook => {
  const entries = Arr.map(Record.toEntries(widths), ([name, width]) => {
    const column = parseColumn(name)
    if (!Number.isFinite(width) || width <= 0) {
      throw OfficeError.make({ reason: Unsupported.make({ message: `${name}: column width must be positive` }) })
    }
    return [column, width] as const
  })
  if (entries.length === 0) return self
  const { path, xml } = getSheet(self, sheet)
  const overrides = new Map(entries)
  const existing = Arr.flatMap(childrenNamed(child(xml, "cols") ?? el("cols"), "col"), (col) => {
    const min = Number(col.attributes.min)
    const max = Number(col.attributes.max)
    const kept: Array<Xml.Element> = []
    let start = min
    for (let index = min; index <= max; index++) {
      if (overrides.has(index)) {
        if (start < index) kept.push(withAttributes(col, { min: String(start), max: String(index - 1) }))
        start = index + 1
      }
    }
    if (start <= max) kept.push(withAttributes(col, { min: String(start), max: String(max) }))
    return kept
  })
  const added = Arr.map(
    entries,
    ([column, width]) => el("col", { min: String(column), max: String(column), width: String(width), customWidth: "1" })
  )
  const cols = [...existing, ...added].sort((a, b) => Number(a.attributes.min) - Number(b.attributes.min))
  const next = updateChild(xml, "cols", ["sheetData"], () => el("cols", {}, cols))
  return make(Opc.setXml(self.package, path, next), self.main)
})

const lastRow = (sheet: Xml.Element): Position | undefined => {
  const filled = Arr.filter(rowsOf(sheet), (row) => Arr.some(elements(row.element), (cell) => cell.children.length > 0))
  return filled[filled.length - 1]
}

const appendCells = (
  self: Workbook,
  sheet: string,
  rows: ReadonlyArray<ReadonlyArray<readonly [column: number, input: Input]>>,
  header: number | undefined
): Workbook => {
  const last = lastRow(getSheet(self, sheet).xml)
  const first = (last?.index ?? 0) + 1
  // New records look like the one above them, but not like the header
  const styles = last === undefined || header === undefined || last.index <= header
    ? new Map<number, number>()
    : new Map(Arr.map(cellsOf(last.element), (cell) => [cell.index, Number(cell.element.attributes.s ?? 0)]))
  const writes = Arr.flatMap(
    rows,
    (row, offset) =>
      Arr.map(row, ([column, input]): Write => ({ row: first + offset, column, input, style: styles.get(column) }))
  )
  return writeCells(self, sheet, writes)
}

/**
 * Adds rows below the last one that has content, starting in column `A`.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, or a number is not finite.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const appendRows: {
  (sheet: string, rows: ReadonlyArray<ReadonlyArray<Input>>): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, rows: ReadonlyArray<ReadonlyArray<Input>>): Workbook
} = dual(3, (self: Workbook, sheet: string, rows: ReadonlyArray<ReadonlyArray<Input>>): Workbook =>
  appendCells(
    self,
    sheet,
    Arr.map(
      rows,
      (row) => Arr.filter(Arr.map(row, (input, index) => [index + 1, input] as const), ([, input]) => input !== null)
    ),
    undefined
  ))

// -- records ----------------------------------------------------------------

/**
 * Schema of a record whose encoded fields are cell values, keyed by column header.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface RecordSchema extends Schema.Constraint {
  readonly Encoded: { readonly [column: string]: Value | undefined }
}

interface Header {
  readonly row: number
  readonly columns: ReadonlyMap<string, number>
}

const readHeader = (reader: Reader, sheet: Xml.Element): Option.Option<Header> => {
  for (const row of rowsOf(sheet)) {
    const columns = new Map<string, number>()
    for (const { element, index } of cellsOf(row.element)) {
      const value = readValue(reader, element)
      if (value === null) continue
      const name = Str.trim(Predicate.isTagged(value, "CellError") ? value.code : String(value))
      if (!columns.has(name)) columns.set(name, index)
    }
    if (columns.size > 0) return Option.some({ row: row.index, columns })
  }
  return Option.none()
}

/** Points the issues of a record at the cells they came from. */
const locate = (issue: SchemaIssue.Issue, sheet: string, row: number, header: Header): SchemaIssue.Issue => {
  if (issue._tag === "Composite") {
    const [first, ...others] = issue.issues
    const locateOne = (issue: SchemaIssue.Issue) => locate(issue, sheet, row, header)
    return new SchemaIssue.Composite(issue.ast, [locateOne(first), ...Arr.map(others, locateOne)])
  }
  const column = issue._tag === "Pointer" ? header.columns.get(String(issue.path[0])) : undefined
  return new SchemaIssue.Pointer(
    [column === undefined ? `${sheet}!${row}` : `${sheet}!${columnName(column)}${row}`],
    issue
  )
}

/**
 * Reads the rows of a sheet as records. The first row with content names the columns.
 *
 * **Details**
 *
 * Empty cells are absent from the record, so a column that can be empty needs an
 * optional field. Rows without any value in a named column are skipped. A
 * `SchemaError` reports every problem in the first bad row, each with the address
 * of its cell, such as `Sales!B4`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const records: {
  <S extends RecordSchema>(
    sheet: string,
    schema: S
  ): (
    self: Workbook
  ) => Effect.Effect<ReadonlyArray<S["Type"]>, OfficeError | Schema.SchemaError, S["DecodingServices"]>
  <S extends RecordSchema>(
    self: Workbook,
    sheet: string,
    schema: S
  ): Effect.Effect<ReadonlyArray<S["Type"]>, OfficeError | Schema.SchemaError, S["DecodingServices"]>
} = dual(
  3,
  Effect.fnUntraced(function*<S extends RecordSchema>(self: Workbook, sheet: string, schema: S) {
    const reader = makeReader(self)
    const { xml } = yield* Effect.fromResult(findSheet(self, sheet))
    const found = readHeader(reader, xml)
    if (Option.isNone(found)) return []
    const header = found.value
    const names = new Map(Arr.map([...header.columns], ([name, column]) => [column, name]))
    const decode = Schema.decodeUnknownEffect(schema, { errors: "all" })
    const out: Array<S["Type"]> = []
    for (const row of rowsOf(xml)) {
      if (row.index <= header.row) continue
      const record: { [column: string]: Value } = {}
      for (const { element, index } of cellsOf(row.element)) {
        const name = names.get(index)
        const value = readValue(reader, element)
        if (name !== undefined && value !== null) record[name] = value
      }
      if (Record.keys(record).length === 0) continue
      const decoded = yield* decode(record).pipe(
        Effect.mapError((error) => new Schema.SchemaError(locate(error.issue, sheet, row.index, header)))
      )
      out.push(decoded)
    }
    return out
  })
)

/**
 * Adds records below the last row of a sheet, matching fields to columns by header.
 *
 * **Details**
 *
 * An empty sheet gets a header first. New rows take the cell formats of the row
 * above them. Fails with a `NotFound` `OfficeError` when a field has no column.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const appendRecords: {
  <S extends RecordSchema>(
    sheet: string,
    schema: S,
    records: ReadonlyArray<S["Type"]>
  ): (self: Workbook) => Effect.Effect<Workbook, OfficeError | Schema.SchemaError, S["EncodingServices"]>
  <S extends RecordSchema>(
    self: Workbook,
    sheet: string,
    schema: S,
    records: ReadonlyArray<S["Type"]>
  ): Effect.Effect<Workbook, OfficeError | Schema.SchemaError, S["EncodingServices"]>
} = dual(
  4,
  Effect.fnUntraced(function*<S extends RecordSchema>(
    self: Workbook,
    sheet: string,
    schema: S,
    records: ReadonlyArray<S["Type"]>
  ) {
    const encode = Schema.encodeEffect(schema)
    const rows: ReadonlyArray<S["Encoded"]> = yield* Effect.forEach(records, (record) => encode(record), {
      concurrency: 1
    })
    const fields = Arr.dedupe(Arr.flatMap(rows, (row) => Record.keys(row)))
    if (fields.length === 0) return self
    const { xml } = yield* Effect.fromResult(findSheet(self, sheet))
    const found = readHeader(makeReader(self), xml)
    const workbook = Option.isSome(found)
      ? self
      : appendRows(self, sheet, [Arr.map(fields, (field) => styled(field, { bold: true }))])
    const header = Option.getOrElse(found, (): Header => ({
      row: 1,
      columns: new Map(Arr.map(fields, (field, index) => [field, index + 1]))
    }))
    const missing = Arr.filter(fields, (field) => !header.columns.has(field))
    if (Arr.isReadonlyArrayNonEmpty(missing)) {
      const message = `${sheet} has no column named ${Arr.join(missing, " or ")}`
      return yield* OfficeError.make({ reason: NotFound.make({ message }) })
    }
    const cells = Arr.map(
      rows,
      (row) =>
        Arr.flatMap(
          Record.toEntries(row),
          ([field, value]) => value === undefined ? [] : [[header.columns.get(field)!, value] as const]
        )
    )
    return appendCells(workbook, sheet, cells, header.row)
  })
)

/**
 * Marks a workbook (such as one opened from an `.xltx` template) as a standard
 * `.xlsx` workbook by updating its main content type.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const asWorkbook = (self: Workbook): Workbook =>
  make(Opc.setContentType(self.package, self.main, sheetType("sheet.main")), self.main)

const formatCsvCell = (value: Value | null): string => {
  if (value === null) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") return String(value)
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE"
  if (DateTime.isDateTime(value)) return DateTime.formatIso(value)
  return value.code
}

/**
 * Exports a sheet to CSV (or TSV when `delimiter: "\t"`) using `effect/encoding/Csv`.
 *
 * **Details**
 *
 * Formulas export their last cached value, or empty string when never evaluated.
 * Set `bom: true` to prepend a UTF-8 BOM (`\uFEFF`) so Excel on Windows detects
 * UTF-8 encoding automatically.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const toCsv: {
  (sheet: string, options?: {
    readonly delimiter?: string | undefined
    readonly newline?: "\n" | "\r\n" | undefined
    readonly bom?: boolean | undefined
  }): (self: Workbook) => Effect.Effect<string, OfficeError>
  (self: Workbook, sheet: string, options?: {
    readonly delimiter?: string | undefined
    readonly newline?: "\n" | "\r\n" | undefined
    readonly bom?: boolean | undefined
  }): Effect.Effect<string, OfficeError>
} = dual(
  (args) => typeof args[0] !== "string",
  Effect.fnUntraced(function*(
    self: Workbook,
    sheet: string,
    options?: {
      readonly delimiter?: string | undefined
      readonly newline?: "\n" | "\r\n" | undefined
      readonly bom?: boolean | undefined
    }
  ) {
    const { xml } = yield* Effect.fromResult(findSheet(self, sheet))
    const reader = makeReader(self)
    const parsedRows = rowsOf(xml)
    if (parsedRows.length === 0) return options?.bom === true ? "\uFEFF" : ""
    const maxCol = Arr.reduce(parsedRows, 0, (max, row) => {
      const cells = cellsOf(row.element)
      return cells.length === 0 ? max : Math.max(max, cells[cells.length - 1]!.index)
    })
    const maxRow = parsedRows[parsedRows.length - 1]!.index
    const byRow = new Map(Arr.map(parsedRows, (row) => [row.index, row.element]))
    const grid = Arr.makeBy(maxRow, (rowIndex) => {
      const row = byRow.get(rowIndex + 1)
      if (row === undefined) return Arr.makeBy(maxCol, () => "")
      const byCol = new Map(Arr.map(cellsOf(row), ({ element, index }) => [index, readValue(reader, element)]))
      return Arr.makeBy(maxCol, (colIndex) => formatCsvCell(byCol.get(colIndex + 1) ?? null))
    })
    const body = yield* Stream.fromIterable(grid).pipe(
      Stream.pipeThroughChannel(Csv.encodeString({ delimiter: options?.delimiter, newline: options?.newline })),
      Stream.runCollect,
      Effect.map(Arr.join(""))
    )
    return options?.bom === true ? `\uFEFF${body}` : body
  })
)

/**
 * Adds a sheet populated from CSV (or TSV) text, parsed with `effect/encoding/Csv`.
 *
 * **Details**
 *
 * Numeric strings (`"42"`, `"3.14"`) are stored as numbers unless `parseNumbers` is `false`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const addSheetFromCsv: {
  (name: string, csv: string, options?: {
    readonly delimiter?: string | undefined
    readonly ignoreEmptyLines?: boolean | undefined
    readonly parseNumbers?: boolean | undefined
  }): (self: Workbook) => Effect.Effect<Workbook, OfficeError | Csv.CsvError>
  (self: Workbook, name: string, csv: string, options?: {
    readonly delimiter?: string | undefined
    readonly ignoreEmptyLines?: boolean | undefined
    readonly parseNumbers?: boolean | undefined
  }): Effect.Effect<Workbook, OfficeError | Csv.CsvError>
} = dual(
  (args) => typeof args[0] !== "string",
  Effect.fnUntraced(function*(
    self: Workbook,
    name: string,
    csv: string,
    options?: {
      readonly delimiter?: string | undefined
      readonly ignoreEmptyLines?: boolean | undefined
      readonly parseNumbers?: boolean | undefined
    }
  ) {
    const rows = yield* Stream.make(csv).pipe(
      Stream.pipeThroughChannel(
        Csv.decodeString({
          delimiter: options?.delimiter,
          ignoreEmptyLines: options?.ignoreEmptyLines ?? true
        })
      ),
      Stream.runCollect
    )
    const parseNumbers = options?.parseNumbers ?? true
    const toCell = (value: string): Input => {
      if (value === "") return null
      if (parseNumbers && /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value)) {
        const n = Number(value)
        if (Number.isFinite(n)) return n
      }
      return value
    }
    return addSheet(self, name, Arr.map(rows, (row) => Arr.map(row, toCell)))
  })
)

// -- bytes ------------------------------------------------------------------

/**
 * Reads an Excel workbook.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Workbook, OfficeError> = Effect.fn("Xlsx.decode")(
  function*(bytes: Uint8Array) {
    const workbook = yield* openFile("Workbook", bytes, { root: "workbook", xmlns: "xmlns", namespace })
    const pkg = yield* Opc.parseParts(
      workbook.package,
      Arr.flatMap(
        ["worksheet", "styles", "sharedStrings"],
        (type) => Opc.related(workbook.package, workbook.main, type)
      )
    )
    return make(pkg, workbook.main)
  }
)

/**
 * Writes an Excel workbook.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Workbook): Effect.Effect<Uint8Array, OfficeError> =>
  sheetElements(self).length === 0
    ? Effect.fail(OfficeError.make({ reason: Unsupported.make({ message: "A workbook needs at least one sheet" }) }))
    : Opc.encode(self.package)
