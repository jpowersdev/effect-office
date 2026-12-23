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
import * as Bytes from "effect/Bytes"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import type * as Csv from "effect/encoding/Csv"
import * as Xml from "effect/encoding/Xml"
import * as Zip from "effect/encoding/Zip"
import { dual, pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import type * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as SchemaIssue from "effect/SchemaIssue"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import type * as Chart from "./Chart.ts"
import {
  columnName,
  formatAddress,
  fromSerial,
  isDateFormat,
  parseAddress,
  parseColumn,
  toSerial,
  tryParseAddress
} from "./internal/cells.ts"
import * as ChartXml from "./internal/chartXml.ts"
import { type CoreMetadata, corePropsPath, readCoreMetadata, writeCoreMetadata } from "./internal/coreProps.ts"
import { decodeCsvGrid, encodeCsvGrid, parseCsvCell } from "./internal/csv.ts"
import { makeFile, openFile } from "./internal/file.ts"
import { inspectImage } from "./internal/images.ts"
import { formatNumber, formatText } from "./internal/numberFormat.ts"
import { utf8Encode } from "./internal/text.ts"
import { theme as officeTheme } from "./internal/theme.ts"
import { styleReader } from "./internal/xlsxStyles.ts"
import {
  child,
  childrenNamed,
  descend,
  descendants,
  el,
  elements,
  mapChildren,
  ownText,
  print,
  sanitizeXml10,
  updateChild,
  withAttributes,
  withChildren
} from "./internal/xml.ts"
import { InvalidArchive, InvalidXml, NotFound, OfficeError, Unsupported } from "./OfficeError.ts"
import * as Opc from "./Opc.ts"
import * as RichText from "./RichText.ts"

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
 * Line of a cell border, as Excel names them.
 *
 * @stability experimental
 * @category models
 * @since 0.7.0
 */
export type BorderStyle =
  | "hair"
  | "thin"
  | "medium"
  | "thick"
  | "double"
  | "dotted"
  | "dashed"
  | "dashDot"
  | "dashDotDot"
  | "mediumDashed"
  | "mediumDashDot"
  | "mediumDashDotDot"
  | "slantDashDot"

/**
 * One side of a cell border.
 *
 * **Details**
 *
 * `color` is hex RGB, black by default, and `style` is `"thin"` by default.
 *
 * @stability experimental
 * @category models
 * @since 0.7.0
 */
export interface BorderLine {
  readonly color?: string | undefined
  readonly style?: BorderStyle | undefined
}

/**
 * Borders on the sides of a cell.
 *
 * **Details**
 *
 * A string is the hex RGB color of a thin line, and `false` removes the line the cell
 * already has. A side that is left out keeps its line.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface CellBorder {
  readonly top?: string | BorderLine | false | undefined
  readonly bottom?: string | BorderLine | false | undefined
  readonly left?: string | BorderLine | false | undefined
  readonly right?: string | BorderLine | false | undefined
}

/**
 * Formatting of a cell.
 *
 * **Details**
 *
 * `color` and `fill` are hex RGB strings, such as `"0F172A"`. `size` is in points.
 * `format` is an Excel number format, such as `"0.0%"`. A property that is left out keeps
 * what the cell already has, and `false` turns it off.
 *
 * Without `align`, Excel puts text on the left and numbers on the right, and without
 * `vAlign` it puts both at the bottom. `indent` counts steps of about three spaces from
 * the aligned side, and aligns a cell without an `align` to the left, as Excel does.
 * `rotation` turns the text by -90 to 90 degrees, counterclockwise when positive, and
 * `"stacked"` puts upright letters under each other. `shrinkToFit` makes the text smaller
 * until it fits its column, and does nothing with `wrapText`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface CellStyle {
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly underline?: boolean | undefined
  readonly strike?: boolean | undefined
  readonly font?: string | undefined
  readonly size?: number | undefined
  readonly color?: string | undefined
  readonly fill?: string | undefined
  readonly align?: "left" | "center" | "right" | "fill" | "justify" | "distributed" | undefined
  readonly vAlign?: "top" | "center" | "bottom" | "justify" | "distributed" | undefined
  readonly wrapText?: boolean | undefined
  readonly shrinkToFit?: boolean | undefined
  readonly indent?: number | undefined
  readonly rotation?: number | "stacked" | undefined
  readonly border?: CellBorder | undefined
  readonly format?: string | undefined
}

/**
 * Workbook core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Metadata = CoreMetadata

/**
 * Column display options for `setColumns`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface ColumnOptions {
  readonly width?: number | undefined
  readonly hidden?: boolean | undefined
  /**
   * The format of the column's cells that have none of their own, including cells set
   * later. Cells that already have a format keep it.
   */
  readonly style?: CellStyle | undefined
}

/**
 * Row display options for `setRows`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface RowOptions {
  readonly height?: number | undefined
  readonly hidden?: boolean | undefined
  /**
   * The format of the row's cells that have none of their own, including cells set later.
   * Cells that already have a format keep it. A row format wins over a column format.
   */
  readonly style?: CellStyle | undefined
}

/**
 * Print and page setup options for a worksheet.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface PrintSetup {
  readonly orientation?: "portrait" | "landscape" | undefined
  readonly paperSize?: "letter" | "a4" | "legal" | undefined
  readonly fitToWidth?: number | undefined
  readonly fitToHeight?: number | undefined
  readonly margins?: {
    readonly top?: number | undefined
    readonly right?: number | undefined
    readonly bottom?: number | undefined
    readonly left?: number | undefined
    readonly header?: number | undefined
    readonly footer?: number | undefined
  } | undefined
}

/**
 * Data validation rule for a cell range (`sqref`, e.g. `"B2:B100"`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type DataValidation =
  | {
    readonly range: string
    readonly type: "list"
    readonly values: ReadonlyArray<string> | string
    readonly allowBlank?: boolean | undefined
    readonly promptTitle?: string | undefined
    readonly prompt?: string | undefined
    readonly errorTitle?: string | undefined
    readonly error?: string | undefined
  }
  | {
    readonly range: string
    readonly type: "whole" | "decimal" | "date" | "textLength"
    readonly operator?:
      | "between"
      | "notBetween"
      | "equal"
      | "notEqual"
      | "greaterThan"
      | "lessThan"
      | "greaterThanOrEqual"
      | "lessThanOrEqual"
      | undefined
    readonly min: string | number
    readonly max?: string | number | undefined
    readonly allowBlank?: boolean | undefined
    readonly promptTitle?: string | undefined
    readonly prompt?: string | undefined
    readonly errorTitle?: string | undefined
    readonly error?: string | undefined
  }

/**
 * Conditional formatting rule for a cell range (`sqref`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type ConditionalFormat =
  | {
    readonly range: string
    readonly type: "cellIs"
    readonly operator:
      | "greaterThan"
      | "lessThan"
      | "equal"
      | "notEqual"
      | "between"
      | "greaterThanOrEqual"
      | "lessThanOrEqual"
    readonly formula: string | number
    readonly formula2?: string | number | undefined
    readonly style: Pick<CellStyle, "bold" | "italic" | "color" | "fill">
  }
  | {
    readonly range: string
    readonly type: "expression"
    readonly formula: string
    readonly style: Pick<CellStyle, "bold" | "italic" | "color" | "fill">
  }
  | {
    readonly range: string
    readonly type: "colorScale"
    readonly colors: readonly [string, string] | readonly [string, string, string]
  }
  | {
    readonly range: string
    readonly type: "dataBar"
    readonly color: string
  }

/**
 * Anchor options for placing a PNG/JPEG image onto a worksheet.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface ImageOptions {
  /** Top-left anchor cell address (e.g. `"B2"`). */
  readonly address: string
  /** Width in points (default derived from image dimensions). */
  readonly width?: number | undefined
  /** Height in points (default preserves aspect ratio). */
  readonly height?: number | undefined
  readonly alt?: string | undefined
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
  readonly content: Value | Formula | RichText.Content | null
}

/**
 * Content to put in a cell, where `null` clears it.
 *
 * **Details**
 *
 * Text can have several formats in one cell: pass `RichText.text`, or an array of strings
 * and `RichText.text`. Each piece starts from the cell's own font.
 *
 * **Gotchas**
 *
 * Excel has no highlighting for part of a cell's text, so `highlight` throws. Give the
 * cell a `fill` instead.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Input = Value | Formula | RichText.Content | Styled | null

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
export const styled = (content: Value | Formula | RichText.Content | null, options: CellStyle): Styled => ({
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

const parseRowIndex = (raw: string): number => {
  const n = /^\d+$/.test(raw) ? Number(raw) : Number.NaN
  if (!Number.isInteger(n) || n < 1 || n > 1_048_576) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Worksheet row index must be an integer in 1..1048576, got "${raw}"` })
    })
  }
  return n
}

const rowsOf = (sheet: Xml.Element): ReadonlyArray<Position> => {
  const list = positions(child(sheet, "sheetData"), "row", parseRowIndex)
  for (const row of list) {
    if (row.index > 1_048_576) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: `Worksheet row index must be an integer in 1..1048576, got ${row.index}` })
      })
    }
  }
  return list
}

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

/** A date in ISO form, which strict workbooks use. A time without a date is on the first day, as when it is a number. */
const isoValue = (raw: string, date1904: boolean): Value => {
  const time = /^T?(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?Z?$/.exec(raw)
  if (time !== null) {
    const seconds = Number(time[1]) * 3600 + Number(time[2]) * 60 + Number(time[3] ?? 0)
    return DateTime.makeUnsafe(fromSerial(seconds / 86_400, date1904))
  }
  return Option.match(DateTime.make(raw), { onNone: () => raw, onSome: DateTime.toUtc })
}

const readValue = (reader: Reader, cell: Xml.Element): Value | null => {
  if (cell.attributes.t === "inlineStr") return stringOf(child(cell, "is"))
  const value = child(cell, "v")
  if (value === undefined) return null
  const raw = ownText(value)
  // Producers that do not calculate formulas, such as openpyxl, write an empty <v/>
  if (raw.length === 0 && cell.attributes.t !== "str") return null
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
      return isoValue(raw, reader.date1904)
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
  const sheetRows = rowsOf(xml)
  const sharedMasters = collectSharedMasters(xml)
  let formulaCellCount = 0
  if (sharedMasters.size > 0) {
    for (const r of sheetRows) {
      for (const c of cellsOf(r.element)) {
        if (child(c.element, "f") !== undefined) formulaCellCount++
      }
    }
  }
  const formulaBudget = makeFormulaExpansionBudget(formulaCellCount)
  return Arr.flatMap(sheetRows, (row) =>
    Arr.flatMap(cellsOf(row.element), ({ element, index }) => {
      const value = readValue(reader, element)
      const formula = child(element, "f")
      return value === null && formula === undefined ? [] : [{
        address: formatAddress(index, row.index),
        value,
        formula: formula === undefined
          ? undefined
          : resolveCellFormula(sharedMasters, formula, row.index, index, formulaBudget)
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
  const { xml } = getSheet(self, sheet)
  const targetRow = Arr.filter(rowsOf(xml), (r) => r.index === row)[0]
  if (targetRow === undefined) return Option.none()
  const targetCell = Arr.filter(cellsOf(targetRow.element), (c) => c.index === column)[0]
  if (targetCell === undefined) return Option.none()
  const reader = makeReader(self)
  const value = readValue(reader, targetCell.element)
  const formula = child(targetCell.element, "f")
  if (value === null && formula === undefined) return Option.none()
  const resolvedFormula = formula === undefined
    ? undefined
    : formula.attributes.t === "shared" && formula.attributes.si !== undefined
    ? resolveCellFormula(collectSharedMasters(xml), formula, row, column)
    : ownText(formula)
  return Option.some({
    address: formatAddress(column, row),
    value,
    formula: resolvedFormula
  })
})

// -- Formats as shown --------------------------------------------------------

interface ColumnRange {
  readonly min: number
  readonly max: number
  readonly element: Xml.Element
}

const columnRangesOf = (sheet: Xml.Element): ReadonlyArray<ColumnRange> =>
  Arr.map(childrenNamed(child(sheet, "cols") ?? el("cols"), "col"), (col) => ({
    min: Number(col.attributes.min),
    max: Number(col.attributes.max),
    element: col
  }))

/** Each column range's default format, from `<cols>`. */
const columnStylesOf = (sheet: Xml.Element): ReadonlyArray<readonly [min: number, max: number, style: number]> =>
  Arr.flatMap(columnRangesOf(sheet), ({ element, max, min }) => {
    const style = Number(element.attributes.style ?? 0)
    return style === 0 || !Number.isFinite(style) ? [] : [[min, max, style] as const]
  })

const isTrue = (value: string | undefined) => value === "1" || value === "true"

/** The format a cell that does not exist takes: its row's, else its column's. */
const defaultStyle = (
  row: Xml.Element | undefined,
  columnStyles: ReadonlyArray<readonly [number, number, number]>,
  column: number
): number => {
  if (row !== undefined && isTrue(row.attributes.customFormat) && row.attributes.s !== undefined) {
    return Number(row.attributes.s)
  }
  return Arr.findFirst(columnStyles, ([min, max]) => Num.between(column, { minimum: min, maximum: max })).pipe(
    Option.map(([, , style]) => style),
    Option.getOrElse(() => 0)
  )
}

/** The cell format index a cell shows: its own, else its row's or column's. */
const styleIndexAt = (sheet: Xml.Element, column: number, row: number): number => {
  const rowElement = Arr.findFirst(rowsOf(sheet), (r) => r.index === row).pipe(
    Option.map((r) => r.element),
    Option.getOrUndefined
  )
  const cellElement = rowElement === undefined
    ? undefined
    : Option.getOrUndefined(Arr.findFirst(cellsOf(rowElement), (c) => c.index === column))
  return cellElement === undefined
    ? defaultStyle(rowElement, columnStylesOf(sheet), column)
    : Number(cellElement.element.attributes.s ?? 0)
}

/** The top-left cell of the merged range a cell is in, or the cell itself. */
const mergeAnchor = (sheet: Xml.Element, column: number, row: number): readonly [number, number] => {
  for (const { bottom, left, right, top } of mergedRanges(sheet)) {
    if (
      Num.between(column, { minimum: left, maximum: right }) && Num.between(row, { minimum: top, maximum: bottom })
    ) return [left, top]
  }
  return [column, row]
}

const stylesOf = (self: Workbook) => styleReader(relatedXml(self, "styles"), relatedXml(self, "theme"))

/**
 * Returns the format a cell shows, as a viewer shows it.
 *
 * **Details**
 *
 * A cell without a format of its own shows its row's format, else its column's. A cell
 * inside a merged range shows the format of the range's top-left cell, so every cell of a
 * merged, filled block reads with its fill. Theme and indexed colours are given as hex
 * RGB, with the theme's tint applied. Properties the workbook's default font already has,
 * such as its name and size, are left out.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, or the address is not that of a cell. Conditional
 * formats are not applied, and pattern fills read as their pattern colour.
 *
 * @see text for the cell's value as it is shown
 * @see richText for the formats inside a cell's text
 * @see defaultFont for the font that is left out
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const style: {
  (sheet: string, address: string): (self: Workbook) => CellStyle
  (self: Workbook, sheet: string, address: string): CellStyle
} = dual(3, (self: Workbook, sheet: string, address: string): CellStyle => {
  const { column, row } = parseAddress(address)
  const { xml } = getSheet(self, sheet)
  const [anchorColumn, anchorRow] = mergeAnchor(xml, column, row)
  return stylesOf(self).style(styleIndexAt(xml, anchorColumn, anchorRow))
})

/**
 * Returns the pieces of a cell's text, each with the formatting that differs from the
 * cell's own.
 *
 * **Details**
 *
 * `{ ...Xlsx.style(workbook, sheet, address), ...piece }` is how a piece looks. Text with
 * one format throughout is a single piece, and a cell without text has none. The pieces
 * can be written back to a cell with the same format.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, or the address is not that of a cell.
 *
 * **Example** (Reading formats inside a cell)
 *
 * ```ts import.meta.vitest
 * import { RichText, Xlsx } from "@jpowersdev/effect-office"
 *
 * const workbook = Xlsx.empty.pipe(
 *   Xlsx.addSheet("Notes", [[["Due ", RichText.text("today", { bold: true })]]])
 * )
 *
 * const [due, today] = Xlsx.richText(workbook, "Notes", "A1")
 * due // => RichText.text("Due ")
 * today?.bold // => true
 * ```
 *
 * @see style for the cell's own format
 * @stability experimental
 * @category accessors
 * @since 0.7.0
 */
export const richText: {
  (sheet: string, address: string): (self: Workbook) => ReadonlyArray<RichText.Text>
  (self: Workbook, sheet: string, address: string): ReadonlyArray<RichText.Text>
} = dual(3, (self: Workbook, sheet: string, address: string): ReadonlyArray<RichText.Text> => {
  const { column, row } = parseAddress(address)
  const { xml } = getSheet(self, sheet)
  const element = pipe(
    rowsOf(xml),
    Arr.filter((entry) => entry.index === row),
    Arr.flatMap((entry) => cellsOf(entry.element)),
    Arr.findLast((entry) => entry.index === column),
    Option.map((entry) => entry.element),
    Option.getOrUndefined
  )
  if (element === undefined) return []
  const type = element.attributes.t
  const item = type === "inlineStr"
    ? child(element, "is")
    : type === "s"
    ? childrenNamed(relatedXml(self, "sharedStrings") ?? el("sst"), "si")[Number(ownText(child(element, "v")))]
    : undefined
  if (item === undefined) {
    const value = readValue(makeReader(self), element)
    return typeof value === "string" ? [RichText.text(value)] : []
  }
  const styles = stylesOf(self)
  const index = Number(element.attributes.s ?? 0)
  return Arr.flatMap(elements(item), (node) =>
    node.name === "t"
      ? [RichText.text(ownText(node))]
      : node.name === "r"
      ? [RichText.text(ownText(child(node, "t")), styles.run(index, child(node, "rPr")))]
      : [])
})

/**
 * Formats a value with an Excel number format, as Excel shows it in the en-US locale.
 *
 * **Details**
 *
 * Supports General, digit placeholders (`0`, `#`, `?`), thousands separators and scaling
 * commas, percentages, scientific notation, fractions, quoted and escaped text, the `_`
 * and `*` spacing codes, colours (which show nothing), conditions such as `[<1000]`, up to
 * four sections (positive, negative, zero and text), dates and times (including
 * `AM/PM`, fractional seconds and elapsed `[h]`, `[m]` and `[s]`), and `@` for text.
 * Booleans show as `TRUE` and `FALSE`, errors as their code, and `null` as an empty
 * string. Dates are shown from their serial number, counted from 1904 when `date1904` is
 * set.
 *
 * **Example** (Formatting numbers)
 *
 * ```ts import.meta.vitest
 * import { Xlsx } from "@jpowersdev/effect-office"
 *
 * Xlsx.formatValue(1234.5, "#,##0.00") // => "1,234.50"
 * Xlsx.formatValue(0.875, "0.0%") // => "87.5%"
 * Xlsx.formatValue(-42, "0;(0)") // => "(42)"
 * ```
 *
 * @see text to format a cell with its own format
 * @stability experimental
 * @category formatting
 * @since 0.6.0
 */
export const formatValue = (
  value: Value | null,
  format: string,
  options?: { readonly date1904?: boolean | undefined }
): string => {
  const date1904 = options?.date1904 === true
  if (value === null) return ""
  if (typeof value === "string") return formatText(value, format)
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE"
  if (typeof value === "number") return formatNumber(value, format, date1904)
  if (DateTime.isDateTime(value)) {
    const millis = DateTime.toEpochMillis(value)
    const code = format === "General" ? (millis % 86_400_000 === 0 ? "m/d/yyyy" : "m/d/yyyy h:mm") : format
    return formatNumber(toSerial(millis, date1904), code, date1904)
  }
  return value.code
}

/**
 * Returns a cell's value as Excel shows it: formatted with the cell's number format.
 *
 * **Details**
 *
 * A cell without a format of its own uses its row's format, else its column's. An empty
 * cell shows as an empty string. A formula shows its last calculated value.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, or the address is not that of a cell. Text that
 * overflows a column is not cut, and a number too wide for its column is not shown as
 * `###`.
 *
 * @see formatValue to format a value with any format
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const text: {
  (sheet: string, address: string): (self: Workbook) => string
  (self: Workbook, sheet: string, address: string): string
} = dual(3, (self: Workbook, sheet: string, address: string): string => {
  const found = cell(self, sheet, address)
  if (Option.isNone(found)) return ""
  const { column, row } = parseAddress(address)
  const { xml } = getSheet(self, sheet)
  const code = stylesOf(self).formatCode(styleIndexAt(xml, column, row))
  return formatValue(found.value.value, code, { date1904: isDate1904(self) })
})

/**
 * Reads the width, hidden flag and default format of the columns a sheet sets, by column
 * letter.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet. Widths are in Excel character units, as
 * `setColumns` takes them.
 *
 * @see setColumns to change them
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const columnOptions: {
  (sheet: string): (self: Workbook) => { readonly [column: string]: ColumnOptions }
  (self: Workbook, sheet: string): { readonly [column: string]: ColumnOptions }
} = dual(2, (self: Workbook, sheet: string): { readonly [column: string]: ColumnOptions } => {
  const { xml } = getSheet(self, sheet)
  const styles = stylesOf(self)
  const out: Record<string, ColumnOptions> = {}
  for (const { element, max, min } of columnRangesOf(xml)) {
    if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || max > 16_384) continue
    const width = Number(element.attributes.width)
    const styleId = Number(element.attributes.style ?? 0)
    const options: ColumnOptions = {
      ...(Number.isFinite(width) && element.attributes.width !== undefined ? { width } : {}),
      ...(isTrue(element.attributes.hidden) ? { hidden: true } : {}),
      ...(styleId > 0 ? { style: styles.style(styleId) } : {})
    }
    for (let column = min; column <= max; column++) out[columnName(column)] = options
  }
  return out
})

/**
 * Reads the height, hidden flag and default format of the rows a sheet sets, by row
 * number.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet. Only rows that set one of these are listed.
 *
 * @see setRows to change them
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const rowOptions: {
  (sheet: string): (self: Workbook) => { readonly [row: number]: RowOptions }
  (self: Workbook, sheet: string): { readonly [row: number]: RowOptions }
} = dual(2, (self: Workbook, sheet: string): { readonly [row: number]: RowOptions } => {
  const { xml } = getSheet(self, sheet)
  const styles = stylesOf(self)
  const out: Record<number, RowOptions> = {}
  for (const { element, index } of rowsOf(xml)) {
    const height = Number(element.attributes.ht)
    const styleId = isTrue(element.attributes.customFormat) ? Number(element.attributes.s ?? 0) : 0
    const options: RowOptions = {
      ...(isTrue(element.attributes.customHeight) && Number.isFinite(height) ? { height } : {}),
      ...(isTrue(element.attributes.hidden) ? { hidden: true } : {}),
      ...(styleId > 0 ? { style: styles.style(styleId) } : {})
    }
    if (options.height !== undefined || options.hidden === true || options.style !== undefined) out[index] = options
  }
  return out
})

const readRows = (self: Workbook, xml: Xml.Element): ReadonlyArray<ReadonlyArray<Value | null>> => {
  const reader = makeReader(self)
  const rawRows = rowsOf(xml)
  if (rawRows.length === 0) return []
  const maxSparseCellsBase = 500_000
  let maxPopulatedRow = 0
  let populatedCells = 0
  let sparseCells = 0
  const rowEntries = new Map<number, Array<Value | null>>()
  for (const row of rawRows) {
    const existing = rowEntries.get(row.index)
    const out: Array<Value | null> = existing ?? []
    for (const { element, index } of cellsOf(row.element)) {
      if (!Number.isInteger(index) || index < 1 || index > 16_384) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Worksheet column index must be an integer in 1..16384, got ${index}`
          })
        })
      }
      const val = readValue(reader, element)
      if (val === null) {
        if (index <= out.length) out[index - 1] = null
        continue
      }
      populatedCells++
      if (index > out.length) {
        const gap = index - 1 - out.length
        if (sparseCells + gap > maxSparseCellsBase + populatedCells * 8) {
          throw OfficeError.make({
            reason: Unsupported.make({
              message: `Worksheet exceeds the maximum sparse cell limit (${maxSparseCellsBase})`
            })
          })
        }
        sparseCells += gap
        while (out.length < index) out.push(null)
      }
      out[index - 1] = val
    }
    while (out.length > 0 && out[out.length - 1] === null) out.pop()
    if (out.length > 0) {
      rowEntries.set(row.index, out)
      if (row.index > maxPopulatedRow) maxPopulatedRow = row.index
    }
  }
  if (maxPopulatedRow === 0) return []
  const emptyRow: ReadonlyArray<Value | null> = []
  return Arr.makeBy(maxPopulatedRow, (idx) => rowEntries.get(idx + 1) ?? emptyRow)
}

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
} = dual(
  2,
  (self: Workbook, sheet: string): ReadonlyArray<ReadonlyArray<Value | null>> =>
    readRows(self, getSheet(self, sheet).xml)
)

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

type Side = "left" | "right" | "top" | "bottom"

const borderSide = (side: Side, line: string | BorderLine | false): Xml.Element => {
  if (line === false) return el(side)
  const { color = "000000", style = "thin" } = typeof line === "string" ? { color: line } : line
  return el(side, { style }, [el("color", { rgb: `FF${color}` })])
}

/** Changes the font of a cell or of a piece of its text, leaving the rest of it as it is. */
const fontWith = (initial: Xml.Element, options: RichText.TextStyle): Xml.Element => {
  let font = initial
  const without = (...names: ReadonlyArray<string>) => {
    font = withChildren(font, Arr.filter(elements(font), (node) => !names.includes(node.name)))
  }
  const flag = (name: string, value: boolean | undefined) => {
    if (value === true) font = insertInOrder(font, fontOrder, el(name))
    if (value === false) without(name)
  }
  flag("b", options.bold)
  flag("i", options.italic)
  flag("strike", options.strike)
  flag("u", options.underline)
  if (options.size !== undefined) font = insertInOrder(font, fontOrder, el("sz", { val: String(options.size) }))
  if (options.color !== undefined) font = insertInOrder(font, fontOrder, el("color", { rgb: `FF${options.color}` }))
  if (options.font !== undefined) {
    // These describe the old font, and `scheme` would keep the theme's font in its place
    without("family", "charset", "scheme")
    font = insertInOrder(font, fontOrder, el("name", { val: options.font }))
  }
  return font
}

const changesFont = (options: RichText.TextStyle): boolean =>
  options.bold !== undefined || options.italic !== undefined || options.underline !== undefined ||
  options.strike !== undefined || options.font !== undefined || options.size !== undefined ||
  options.color !== undefined

const textRotation = (rotation: number | "stacked"): string => {
  if (rotation === "stacked") return "255"
  if (!Number.isInteger(rotation) || rotation < -90 || rotation > 90) {
    const message = `Text rotation must be a whole number of degrees from -90 to 90, got ${rotation}`
    throw OfficeError.make({ reason: Unsupported.make({ message }) })
  }
  // Clockwise angles follow the counterclockwise ones
  return String(rotation < 0 ? 90 - rotation : rotation)
}

const changesAlignment = (options: CellStyle): boolean =>
  options.align !== undefined || options.vAlign !== undefined || options.wrapText !== undefined ||
  options.shrinkToFit !== undefined || options.indent !== undefined || options.rotation !== undefined

const alignmentWith = (current: Xml.Element, options: CellStyle): Xml.Element => {
  if (options.indent !== undefined && (!Number.isInteger(options.indent) || options.indent < 0)) {
    const message = `Cell indent must be a whole number of steps, got ${options.indent}`
    throw OfficeError.make({ reason: Unsupported.make({ message }) })
  }
  const horizontal = options.align ?? current.attributes.horizontal
  return withAttributes(current, {
    ...(horizontal !== undefined
      ? { horizontal }
      : options.indent !== undefined && options.indent > 0
      ? { horizontal: "left" }
      : {}),
    ...(options.vAlign === undefined ? {} : { vertical: options.vAlign }),
    ...(options.wrapText === undefined ? {} : { wrapText: options.wrapText ? "1" : "0" }),
    ...(options.shrinkToFit === undefined ? {} : { shrinkToFit: options.shrinkToFit ? "1" : "0" }),
    ...(options.indent === undefined ? {} : { indent: String(options.indent) }),
    ...(options.rotation === undefined ? {} : { textRotation: textRotation(options.rotation) })
  })
}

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
      if (changesFont(options)) {
        const current = elements(child(styles, "fonts") ?? el("fonts"))[Number(xf.attributes.fontId ?? 0)]
        const font = fontWith(current ?? el("font"), options)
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
        const pick = (side: Side, line: string | BorderLine | false | undefined) =>
          line !== undefined ? borderSide(side, line) : child(existing, side) ?? el(side)
        const border = el("border", existing?.attributes ?? {}, [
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
      if (changesAlignment(options)) {
        const alignment = alignmentWith(child(xf, "alignment") ?? el("alignment"), options)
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

/** The font a cell format uses. */
const fontAt = (workbook: Workbook, style: number): Xml.Element => {
  const styles = relatedXml(workbook, "styles") ?? emptyStyles
  const xf = elements(child(styles, "cellXfs") ?? el("cellXfs"))[style]
  return elements(child(styles, "fonts") ?? el("fonts"))[Number(xf?.attributes.fontId ?? 0)] ?? el("font")
}

/**
 * Returns the font of cells that do not set one.
 *
 * **Details**
 *
 * This is the font that `style` leaves out. A property the file does not set is left out.
 *
 * @see setDefaultFont to change it
 * @stability experimental
 * @category accessors
 * @since 0.7.0
 */
export const defaultFont = (
  self: Workbook
): { readonly font?: string | undefined; readonly size?: number | undefined } => {
  const font = fontAt(self, 0)
  const name = child(font, "name")?.attributes.val
  const size = child(font, "sz")?.attributes.val
  return { ...(name === undefined ? {} : { font: name }), ...(size === undefined ? {} : { size: Number(size) }) }
}

/**
 * Changes the font of cells that do not set one, which is Arial at 10 points in a new
 * workbook.
 *
 * **Details**
 *
 * The rest of the workbook follows, whether it was written before or after: a bold cell
 * without a font of its own changes to the new font as well.
 *
 * **Gotchas**
 *
 * A cell that sets the same font or size as the old default is not told apart from one that
 * sets none, and changes too. Excel measures column widths in digits of the default font,
 * so a larger font makes the same width wider. Throws when the size is not positive.
 *
 * **Example** (Using the font of Excel's older templates)
 *
 * ```ts import.meta.vitest
 * import { Xlsx } from "@jpowersdev/effect-office"
 *
 * const workbook = Xlsx.empty.pipe(
 *   Xlsx.addSheet("Sales", [["Region", "Q4"]]),
 *   Xlsx.setDefaultFont({ font: "Calibri", size: 11 })
 * )
 *
 * Xlsx.defaultFont(workbook) // => { font: "Calibri", size: 11 }
 * ```
 *
 * @see defaultFont to read it
 * @stability experimental
 * @category editing
 * @since 0.7.0
 */
export const setDefaultFont: {
  (options: { readonly font?: string | undefined; readonly size?: number | undefined }): (self: Workbook) => Workbook
  (self: Workbook, options: { readonly font?: string | undefined; readonly size?: number | undefined }): Workbook
} = dual(2, (
  self: Workbook,
  options: { readonly font?: string | undefined; readonly size?: number | undefined }
): Workbook => {
  if (options.size !== undefined && (!Number.isFinite(options.size) || options.size <= 0)) {
    throw OfficeError.make({ reason: Unsupported.make({ message: `Font size must be positive, got ${options.size}` }) })
  }
  const old = defaultFont(self)
  const restyle = (font: Xml.Element): Xml.Element =>
    fontWith(font, {
      font: child(font, "name")?.attributes.val === old.font ? options.font : undefined,
      size: Number(child(font, "sz")?.attributes.val) === old.size ? options.size : undefined
    })
  let pkg = Opc.updateRelated(self.package, self.main, {
    path: "xl/styles.xml",
    type: "styles",
    contentType: sheetType("styles"),
    initial: emptyStyles,
    update: (styles) =>
      updateChild(styles, "fonts", ["fills", "borders", "cellStyleXfs", "cellXfs"], (fonts) => {
        const [first = el("font"), ...rest] = elements(fonts ?? el("fonts"))
        return list("fonts", fontWith(first, options), ...Arr.map(rest, restyle))
      })
  })
  // Pieces of text hold a font of their own
  const restyleRuns = (item: Xml.Element) =>
    mapChildren(
      item,
      (run) =>
        run.name !== "r" ?
          run :
          mapChildren(run, (node) => node.name === "rPr" ? runProperties(restyle(runFont(node))) : node)
    )
  const strings = Opc.related(pkg, self.main, "sharedStrings")[0]
  const shared = strings === undefined ? undefined : Opc.getXml(pkg, strings)
  if (strings !== undefined && shared !== undefined) {
    pkg = Opc.setXml(pkg, strings, mapChildren(shared, restyleRuns))
  }
  for (const name of sheetNames(self)) {
    const { path, xml } = getSheet(self, name)
    const next = mapChildren(
      xml,
      (data) =>
        data.name !== "sheetData" ?
          data :
          mapChildren(
            data,
            (row) =>
              mapChildren(
                row,
                (cell) =>
                  cell.attributes.t !== "inlineStr" ?
                    cell :
                    mapChildren(cell, (item) => item.name === "is" ? restyleRuns(item) : item)
              )
          )
    )
    if (next !== xml) pkg = Opc.setXml(pkg, path, next)
  }
  return make(pkg, self.main)
})

// -- writing ----------------------------------------------------------------

// Text in a cell names its font `rFont`, where a cell format has `name`
const renamed = (element: Xml.Element, name: string, from: string, to: string): Xml.Element =>
  el(
    name,
    element.attributes,
    Arr.map(elements(element), (node) => node.name === from ? el(to, node.attributes, node.children) : node)
  )

const runFont = (properties: Xml.Element) => renamed(properties, "font", "rFont", "name")

const runProperties = (font: Xml.Element) => renamed(font, "rPr", "name", "rFont")

const textElement = (text: string): Xml.Element =>
  el("t", /^\s|\s$/.test(text) ? { "xml:space": "preserve" } : {}, [text])

const isRichText = (content: Input): content is RichText.Text | ReadonlyArray<string | RichText.Text> =>
  Arr.isArray(content) || Predicate.isTagged(content, "Text")

const richTextElement = (address: string, content: RichText.Content, font: Xml.Element): Xml.Element =>
  el(
    "is",
    {},
    Arr.map(RichText.toTexts(content), (piece, index) => {
      if (piece.highlight !== undefined) {
        const message = `${address}: Excel cannot highlight part of a cell's text. Give the cell a fill instead`
        throw OfficeError.make({ reason: Unsupported.make({ message }) })
      }
      // Only the first piece takes the cell's font when it has none
      return el("r", {}, [
        ...(index === 0 && !changesFont(piece) ? [] : [runProperties(fontWith(font, piece))]),
        textElement(piece.text)
      ])
    })
  )

const isStyled = (input: Input): input is Styled => Predicate.isTagged(input, "Styled")

const cellElement = (
  address: string,
  style: number,
  content: Value | Formula | Xml.Element | null,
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
    return cell({ t: "inlineStr" }, el("is", {}, [textElement(content)]))
  }
  if (typeof content === "number") return number(content)
  if (typeof content === "boolean") return cell({ t: "b" }, el("v", {}, [content ? "1" : "0"]))
  if ("children" in content) return cell({ t: "inlineStr" }, content)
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

const sortByIndex = (entries: ReadonlyMap<number, Xml.Element>): ReadonlyArray<Position> =>
  pipe(
    Arr.fromIterable(entries),
    Arr.map(([index, element]): Position => ({ index, element })),
    Arr.sortWith((entry) => entry.index, Num.Order)
  )

const writeCells = (self: Workbook, sheet: string, writes: ReadonlyArray<Write>): Workbook => {
  if (writes.length === 0) return self
  const { path, xml } = getSheet(self, sheet)
  const date1904 = isDate1904(self)
  const dateStyles = makeReader(self).dateStyles
  const rows = new Map(Arr.map(rowsOf(xml), (row) => [row.index, row.element]))
  const columnStyles = columnStylesOf(xml)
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
    // A new cell takes its row's format, else its column's, as Excel gives a cell typed there
    let id = existing === undefined
      ? style ?? defaultStyle(rows.get(row), columnStyles, column)
      : Number(existing.attributes.s ?? 0)
    const date = DateTime.isDateTime(content) && options?.format === undefined && !dateStyles.has(id)
      ? DateTime.toEpochMillis(content) % 86_400_000 === 0 ? "date" : "dateTime"
      : undefined
    if (options !== undefined || date !== undefined) {
      const [next, styleId] = ensureStyle(workbook, id, {
        bold: options?.bold,
        italic: options?.italic,
        underline: options?.underline,
        strike: options?.strike,
        font: options?.font,
        size: options?.size,
        color: options?.color,
        fill: options?.fill,
        align: options?.align,
        vAlign: options?.vAlign,
        wrapText: options?.wrapText,
        shrinkToFit: options?.shrinkToFit,
        indent: options?.indent,
        rotation: options?.rotation,
        border: options?.border,
        format: options?.format,
        date
      })
      workbook = next
      id = styleId
    }
    const item = isRichText(content) ? richTextElement(address, content, fontAt(workbook, id)) : content
    cells.set(column, cellElement(address, id, item, date1904))
  }

  for (const [index, cells] of touched) {
    const sorted = sortByIndex(cells)
    // `spans` is a hint about which columns the row uses
    const { spans: _, ...attributes } = rows.get(index)?.attributes ?? {}
    rows.set(index, el("row", { ...attributes, r: String(index) }, Arr.map(sorted, (cell) => cell.element)))
  }
  let written = make(Opc.setXml(workbook.package, path, withRows(xml, rows)), self.main)
  const merges = mergedRanges(xml)
  if (merges.length > 0) {
    for (const { column, input, row } of writes) {
      if (!isStyled(input) || input.border === undefined) continue
      const range = Arr.findFirst(merges, (merge) => merge.left === column && merge.top === row)
      if (Option.isSome(range)) written = surroundMerge(written, sheet, range.value, input.border)
    }
  }
  return recalculate(written, replacedFormula)
}

interface MergedRange {
  readonly left: number
  readonly right: number
  readonly top: number
  readonly bottom: number
}

const mergedRanges = (sheet: Xml.Element): ReadonlyArray<MergedRange> =>
  Arr.flatMap(childrenNamed(child(sheet, "mergeCells") ?? el("mergeCells"), "mergeCell"), (merge) => {
    const [from, to] = Str.split(":")(merge.attributes.ref ?? "")
    const a = from === undefined ? undefined : tryParseAddress(from)
    const b = to === undefined ? a : tryParseAddress(to)
    return a === undefined || b === undefined ? [] : [{
      left: Math.min(a.column, b.column),
      right: Math.max(a.column, b.column),
      top: Math.min(a.row, b.row),
      bottom: Math.max(a.row, b.row)
    }]
  })

/**
 * Puts a merged range's border around the whole range. Excel shows the top-left cell's
 * text and fill across the range, but draws each side from the cells along that side.
 */
const surroundMerge = (self: Workbook, sheet: string, range: MergedRange, border: CellBorder): Workbook => {
  const { path, xml } = getSheet(self, sheet)
  const anchor = styleIndexAt(xml, range.left, range.top)
  const rows = new Map(Arr.map(rowsOf(xml), (row) => [row.index, row.element]))
  const styleIds = new Map<string, number>()
  let workbook = self
  const styleFor = (base: number | undefined, column: number, row: number): number => {
    const on = {
      left: column === range.left,
      right: column === range.right,
      top: row === range.top,
      bottom: row === range.bottom
    }
    const key = `${base} ${on.left} ${on.right} ${on.top} ${on.bottom}`
    const known = styleIds.get(key)
    if (known !== undefined) return known
    // A cell that exists keeps the rest of its format. A new one is like the top-left cell
    const inside = base === undefined ? false : undefined
    const outside = (side: Side) => on[side] ? border[side] : inside
    const [next, id] = ensureStyle(workbook, base ?? anchor, {
      border: { left: outside("left"), right: outside("right"), top: outside("top"), bottom: outside("bottom") }
    })
    workbook = next
    styleIds.set(key, id)
    return id
  }
  for (let row = range.top; row <= range.bottom; row++) {
    const element = rows.get(row) ?? el("row", { r: String(row) })
    const cells = new Map(Arr.map(cellsOf(element), (cell) => [cell.index, cell.element]))
    const whole = row === range.top || row === range.bottom
    for (let column = range.left; column <= range.right; column += whole ? 1 : Math.max(1, range.right - range.left)) {
      if (row === range.top && column === range.left) continue
      const existing = cells.get(column)
      const id = styleFor(existing === undefined ? undefined : Number(existing.attributes.s ?? 0), column, row)
      cells.set(column, withAttributes(existing ?? el("c", { r: formatAddress(column, row) }), { s: String(id) }))
    }
    const { spans: _, ...attributes } = element.attributes
    rows.set(row, el("row", attributes, Arr.map(sortByIndex(cells), (cell) => cell.element)))
  }
  return make(Opc.setXml(workbook.package, path, withRows(xml, rows)), self.main)
}

/** Replaces the rows of a sheet. */
const withRows = (sheet: Xml.Element, rows: ReadonlyMap<number, Xml.Element>): Xml.Element => {
  const sorted = Arr.map(sortByIndex(rows), (row) => row.element)
  // Optional, but some readers take it as the size of the sheet
  return updateChild(
    updateChild(sheet, "sheetData", [], (data) => withChildren(data ?? el("sheetData"), sorted)),
    "dimension",
    ["sheetViews", "sheetFormatPr", "cols", "sheetData"],
    () => el("dimension", { ref: usedRange(sorted) })
  )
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
 * Sets column widths (in Excel character units) and/or hidden flags by column letter.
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
  (sheet: string, columns: { readonly [column: string]: number | ColumnOptions }): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, columns: { readonly [column: string]: number | ColumnOptions }): Workbook
} = dual(
  3,
  (self: Workbook, sheet: string, columns: { readonly [column: string]: number | ColumnOptions }): Workbook => {
    const entries = Arr.map(Record.toEntries(columns), ([name, spec]) => {
      const column = parseColumn(name)
      const opts: ColumnOptions = typeof spec === "number" ? { width: spec } : spec
      if (opts.width !== undefined && (!Number.isFinite(opts.width) || opts.width <= 0)) {
        throw OfficeError.make({ reason: Unsupported.make({ message: `${name}: column width must be positive` }) })
      }
      return [column, opts] as const
    })
    if (entries.length === 0) return self
    let workbook = self
    const styleIds = new Map<number, number>()
    for (const [column, opts] of entries) {
      if (opts.style === undefined) continue
      const [next, id] = ensureStyle(workbook, 0, opts.style)
      workbook = next
      styleIds.set(column, id)
    }
    const { path, xml } = getSheet(workbook, sheet)
    const overrides = new Map<number, ColumnOptions>()
    for (const [column, opts] of entries) {
      const prev = overrides.get(column)
      overrides.set(column, prev === undefined ? opts : { ...prev, ...opts })
    }
    const existingByCol = new Map<number, Record<string, string>>()
    const existing = Arr.flatMap(childrenNamed(child(xml, "cols") ?? el("cols"), "col"), (col) => {
      const min = Number(col.attributes.min)
      const max = Number(col.attributes.max)
      const kept: Array<Xml.Element> = []
      let start = min
      for (let index = min; index <= max; index++) {
        if (overrides.has(index)) {
          existingByCol.set(index, col.attributes)
          if (start < index) kept.push(withAttributes(col, { min: String(start), max: String(index - 1) }))
          start = index + 1
        }
      }
      if (start <= max) kept.push(withAttributes(col, { min: String(start), max: String(max) }))
      return kept
    })
    const added = Arr.map(Arr.fromIterable(overrides), ([column, opts]) => {
      const prev = existingByCol.get(column) ?? {}
      const base = opts.hidden === false
        ? Record.filter(prev, (_v, k) => k !== "hidden")
        : prev
      return el("col", {
        ...base,
        min: String(column),
        max: String(column),
        ...(opts.width !== undefined
          ? { width: String(opts.width), customWidth: "1" }
          : prev.width === undefined
          ? { width: "10" }
          : {}),
        ...(opts.hidden === true ? { hidden: "1" } : {}),
        ...(styleIds.has(column) ? { style: String(styleIds.get(column)) } : {})
      })
    })
    const cols = Arr.sortWith([...existing, ...added], (c) => Number(c.attributes.min), Num.Order)
    const next = updateChild(xml, "cols", ["sheetData"], () => el("cols", {}, cols))
    return make(Opc.setXml(workbook.package, path, next), workbook.main)
  }
)

// -- Tier 2 worksheet features ----------------------------------------------

const worksheetOrder: ReadonlyArray<string> = [
  "sheetPr",
  "dimension",
  "sheetViews",
  "sheetFormatPr",
  "cols",
  "sheetData",
  "sheetCalcPr",
  "sheetProtection",
  "protectedRanges",
  "scenarios",
  "autoFilter",
  "sortState",
  "dataConsolidate",
  "customSheetViews",
  "mergeCells",
  "phoneticPr",
  "conditionalFormatting",
  "dataValidations",
  "hyperlinks",
  "printOptions",
  "pageMargins",
  "pageSetup",
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing"
]

const insertSheetChild = (sheetXml: Xml.Element, node: Xml.Element, replaceSameName = true): Xml.Element => {
  const rank = (name: string) => {
    const idx = worksheetOrder.indexOf(name)
    return idx === -1 ? worksheetOrder.length : idx
  }
  const rest = replaceSameName
    ? Arr.filter(elements(sheetXml), (c) => c.name !== node.name)
    : elements(sheetXml)
  const target = rank(node.name)
  const at = Arr.findFirstIndex(rest, (c) => rank(c.name) > target)
  const idx = Option.getOrElse(at, () => rest.length)
  return withChildren(sheetXml, [...Arr.take(rest, idx), node, ...Arr.drop(rest, idx)])
}

/**
 * Reads workbook core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (workbook: Workbook): Metadata => readCoreMetadata(workbook.package)

/**
 * Updates workbook core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setMetadata: {
  (patch: Metadata): (self: Workbook) => Workbook
  (self: Workbook, patch: Metadata): Workbook
} = dual(
  2,
  (self: Workbook, patch: Metadata): Workbook => make(writeCoreMetadata(self.package, patch), self.main)
)

const maxExcelColumn = 16384
const maxExcelRow = 1048576

const tryParseExcelColumn = (letters: string): number | undefined => {
  const upper = Str.toUpperCase(letters)
  let n = 0
  for (let i = 0; i < upper.length; i++) {
    const code = Option.getOrElse(Str.charCodeAt(i)(upper), () => 0)
    if (!Num.between(code, { minimum: 65, maximum: 90 })) return undefined
    n = n * 26 + (code - 64)
  }
  return Num.between(n, { minimum: 1, maximum: maxExcelColumn }) ? n : undefined
}

const tryParseExcelRow = (digits: string): number | undefined => {
  const n = Number(digits)
  return Number.isInteger(n) && n >= 1 && n <= maxExcelRow ? n : undefined
}

const isCellReferenceLike = (name: string): boolean => {
  const m = /^([A-Za-z]{1,3})(\d+)$/.exec(name)
  if (m !== null) {
    return tryParseExcelColumn(m[1]!) !== undefined && tryParseExcelRow(m[2]!) !== undefined
  }
  return /^(?:R\d*C\d*|R|C|TRUE|FALSE)$/i.test(name)
}

const isBareSheetPrefix = (name: string): boolean =>
  /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(name) && !isCellReferenceLike(name)

const formatSheetPrefix = (name: string): string =>
  isBareSheetPrefix(name) ? name : `'${Str.replaceAll("'", "''")(name)}'`

const rewriteFormulaSheetName = (
  formulaText: string,
  oldName: string,
  newName: string,
  existingSheets: ReadonlySet<string>
): string =>
  mapFormulaNonStrings(
    formulaText,
    (seg, prevChar) => {
      const input = prevChar.length > 0 ? `${prevChar}${seg}` : seg
      const offset = prevChar.length
      const re =
        /(?:\[[^\]]+\]|(?<=\]))[\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?!|(?<![\p{L}\p{N}_.#\]])'((?:[^']|'')+)'!|(?<![\p{L}\p{N}_.#\]!$:])([\p{L}_][\p{L}\p{N}_.]*):([\p{L}_][\p{L}\p{N}_.]*)!|(?<![\p{L}\p{N}_.#\]!$])([\p{L}_][\p{L}\p{N}_.]*)!/gu
      let out = ""
      let last = offset
      re.lastIndex = offset
      for (let m = re.exec(input); m !== null; m = re.exec(input)) {
        out += Str.slice(last, m.index)(input)
        const [whole, quoted, s1, s2, single] = m
        if (quoted !== undefined) {
          const rawCandidate = Str.replaceAll("''", "'")(quoted)
          // External workbook references contain '[' or ']' — leave untouched
          if (Str.includes("[")(rawCandidate) || Str.includes("]")(rawCandidate)) {
            out += whole
          } else if (Str.includes(":")(rawCandidate)) {
            const colonParts = Str.split(":")(rawCandidate)
            if (colonParts.length === 2) {
              const [q1, q2] = colonParts
              const m1 = isNamed(oldName)(q1!)
              const m2 = isNamed(oldName)(q2!)
              if (m1 || m2) {
                const n1 = m1 ? newName : q1!
                const n2 = m2 ? newName : q2!
                out += isBareSheetPrefix(n1) && isBareSheetPrefix(n2)
                  ? `${n1}:${n2}!`
                  : `'${Str.replaceAll("'", "''")(n1)}:${Str.replaceAll("'", "''")(n2)}'!`
              } else {
                out += whole
              }
            } else {
              out += whole
            }
          } else {
            out += isNamed(oldName)(rawCandidate) ? `${formatSheetPrefix(newName)}!` : whole
          }
        } else if (s1 !== undefined && s2 !== undefined) {
          const isThreeD = isBareSheetPrefix(s1) &&
            isBareSheetPrefix(s2) &&
            existingSheets.has(Str.toLowerCase(s1)) &&
            existingSheets.has(Str.toLowerCase(s2))
          if (isThreeD) {
            const m1 = isNamed(oldName)(s1)
            const m2 = isNamed(oldName)(s2)
            if (m1 || m2) {
              const n1 = m1 ? newName : s1
              const n2 = m2 ? newName : s2
              out += isBareSheetPrefix(n1) && isBareSheetPrefix(n2)
                ? `${n1}:${n2}!`
                : `'${Str.replaceAll("'", "''")(n1)}:${Str.replaceAll("'", "''")(n2)}'!`
            } else {
              out += whole
            }
          } else {
            // Range operator ':' followed by a single-sheet prefix (e.g. A1:Data!B2 or MyRange:Data!B2)
            out += isNamed(oldName)(s2) ? `${s1}:${formatSheetPrefix(newName)}!` : whole
          }
        } else if (single !== undefined) {
          out += isNamed(oldName)(single) ? `${formatSheetPrefix(newName)}!` : whole
        } else {
          // Unquoted external workbook prefix immediately after ']' — leave untouched
          out += whole
        }
        last = m.index + whole.length
      }
      return out + Str.slice(last)(input)
    },
    true
  )

const extRuleElements = new Set(["x14:dataValidation", "x14:conditionalFormatting", "x14:sparkline"])
const extContainerElements = new Set([
  "x14:dataValidations",
  "x14:conditionalFormattings",
  "x14:sparklines",
  "x14:sparklineGroups"
])

const rewriteExtLstElement = (
  elem: Xml.Element,
  rewriteFormula: (text: string) => string,
  rewriteSqref?: (sqref: string) => string | undefined
): readonly [Xml.Element | undefined, boolean] => {
  if (elem.name === "xm:f") {
    const orig = ownText(elem)
    const updated = rewriteFormula(orig)
    return updated === orig ? [elem, false] : [withChildren(elem, [updated]), true]
  }
  if (elem.name === "xm:sqref" && rewriteSqref !== undefined) {
    const orig = ownText(elem)
    const updated = rewriteSqref(orig)
    if (updated === undefined) return [undefined, true]
    return updated === orig ? [elem, false] : [withChildren(elem, [updated]), true]
  }
  let changed = false
  let dropRule = false
  const nextChildren: Array<Xml.Element | string> = []
  for (const ch of elem.children) {
    if (typeof ch === "string") {
      nextChildren.push(ch)
      continue
    }
    const [nextCh, chChanged] = rewriteExtLstElement(ch, rewriteFormula, rewriteSqref)
    if (chChanged) changed = true
    if (nextCh === undefined) {
      if (
        (ch.name === "xm:sqref" && extRuleElements.has(elem.name)) ||
        (ch.name === "x14:sparklines" && elem.name === "x14:sparklineGroup")
      ) {
        dropRule = true
      }
      continue
    }
    nextChildren.push(nextCh)
  }
  if (dropRule) return [undefined, true]
  if (!changed) return [elem, false]
  const elemChildren = Arr.filter(nextChildren, (c): c is Xml.Element => typeof c !== "string")
  if (
    elemChildren.length === 0 &&
    (extContainerElements.has(elem.name) || elem.name === "ext" || elem.name === "extLst")
  ) {
    return [undefined, true]
  }
  if (extContainerElements.has(elem.name) && elem.attributes.count !== undefined) {
    return [withChildren(withAttributes(elem, { count: String(elemChildren.length) }), nextChildren), true]
  }
  return [withChildren(elem, nextChildren), true]
}

const format3dSheetPrefix = (s1: string, s2: string): string =>
  isBareSheetPrefix(s1) && isBareSheetPrefix(s2)
    ? `${s1}:${s2}`
    : `'${Str.replaceAll("'", "''")(s1)}:${Str.replaceAll("'", "''")(s2)}'`

const rewriteWorksheetFormulas = (
  pkg: Opc.Package,
  sheetPath: string,
  initialXml: Xml.Element,
  transform: (formulaText: string) => string,
  clearCachedValue = false
): { readonly pkg: Opc.Package; readonly touchedFormula: boolean } => {
  let nextPkg = pkg
  let sheetXml = initialXml
  let sheetChanged = false
  let touchedFormula = false
  let rowsChanged = false
  const invalidatedSharedSi = new Set<string>()
  if (clearCachedValue) {
    for (const [siKey, master] of collectSharedMasters(sheetXml)) {
      if (transform(master.formula) !== master.formula) {
        invalidatedSharedSi.add(siKey)
      }
    }
  }
  const nextRows = Arr.map(rowsOf(sheetXml), (r) => {
    let rowChanged = false
    const nextCells = Arr.map(cellsOf(r.element), (c) => {
      const f = child(c.element, "f")
      if (f === undefined) return c.element
      const orig = ownText(f)
      const updated = transform(orig)
      const isInvalidatedSlave = clearCachedValue &&
        f.attributes.t === "shared" &&
        f.attributes.si !== undefined &&
        invalidatedSharedSi.has(normalizeSharedIndex(f.attributes.si))
      if (updated === orig && !isInvalidatedSlave) return c.element
      rowChanged = true
      rowsChanged = true
      sheetChanged = true
      touchedFormula = true
      const withFormula = updated === orig
        ? c.element
        : updateChild(c.element, "f", ["v"], () => withChildren(f, [updated]))
      if (!clearCachedValue) return withFormula
      const nextAttrs = Record.filter(withFormula.attributes, (_v, k) => k !== "t")
      const nextChildren = Arr.filter(elements(withFormula), (ch) => ch.name !== "v")
      return el(withFormula.name, nextAttrs, nextChildren)
    })
    return rowChanged ? withChildren(r.element, nextCells) : r.element
  })
  if (rowsChanged) {
    sheetXml = updateChild(sheetXml, "sheetData", [], (d) => withChildren(d ?? el("sheetData"), nextRows))
  }
  const dvs = child(sheetXml, "dataValidations")
  if (dvs !== undefined) {
    let dvChanged = false
    const mappedDvs = Arr.map(childrenNamed(dvs, "dataValidation"), (dv) => {
      const mappedChildren = Arr.map(elements(dv), (ch) => {
        if (ch.name !== "formula1" && ch.name !== "formula2") return ch
        const orig = ownText(ch)
        const updated = transform(orig)
        if (updated === orig) return ch
        dvChanged = true
        return withChildren(ch, [updated])
      })
      return withChildren(dv, mappedChildren)
    })
    if (dvChanged) {
      sheetChanged = true
      sheetXml = insertSheetChild(sheetXml, withChildren(dvs, mappedDvs))
    }
  }
  if (childrenNamed(sheetXml, "conditionalFormatting").length > 0) {
    let cfChanged = false
    const mappedEls = Arr.map(elements(sheetXml), (n) => {
      if (n.name !== "conditionalFormatting") return n
      const rules = Arr.map(elements(n), (rule) => {
        if (rule.name !== "cfRule") return rule
        const [nextRule, ruleChanged] = rewriteCfRule(rule, transform)
        if (ruleChanged) cfChanged = true
        return nextRule
      })
      return withChildren(n, rules)
    })
    if (cfChanged) {
      sheetChanged = true
      sheetXml = withChildren(sheetXml, mappedEls)
    }
  }
  const extLst = child(sheetXml, "extLst")
  if (extLst !== undefined) {
    const [nextExt, extChanged] = rewriteExtLstElement(extLst, transform)
    if (extChanged) {
      sheetChanged = true
      sheetXml = nextExt === undefined
        ? withChildren(sheetXml, Arr.filter(elements(sheetXml), (n) => n.name !== "extLst"))
        : updateChild(sheetXml, "extLst", [], () => nextExt)
    }
  }
  const hl = child(sheetXml, "hyperlinks")
  if (hl !== undefined) {
    let hlChanged = false
    const mappedLinks = Arr.map(elements(hl), (h) => {
      if (h.name !== "hyperlink" || h.attributes["r:id"] !== undefined || h.attributes.location === undefined) {
        return h
      }
      const updated = transform(h.attributes.location)
      if (updated === h.attributes.location) return h
      hlChanged = true
      return withAttributes(h, { location: updated })
    })
    if (hlChanged) {
      sheetChanged = true
      sheetXml = insertSheetChild(sheetXml, withChildren(hl, mappedLinks))
    }
  }
  if (sheetChanged) {
    nextPkg = Opc.setXml(nextPkg, sheetPath, sheetXml)
  }
  for (const rel of Opc.relationships(nextPkg, sheetPath)) {
    if (rel.type !== "table") continue
    const tableXml = Opc.getXml(nextPkg, rel.path)
    const tcEl = tableXml === undefined ? undefined : child(tableXml, "tableColumns")
    if (tableXml === undefined || tcEl === undefined) continue
    const [nextTc, tcChanged] = rewriteTableColumnsFormulas(tcEl, transform)
    if (tcChanged) {
      nextPkg = Opc.setXml(nextPkg, rel.path, updateChild(tableXml, "tableColumns", [], () => nextTc))
    }
  }
  return { pkg: nextPkg, touchedFormula }
}

const shrink3dSpanOnRemove = (
  s1: string,
  s2: string,
  removedSheet: string,
  sheetOrder: ReadonlyArray<string>,
  refTail: string
): string | undefined => {
  const m1 = isNamed(removedSheet)(s1)
  const m2 = isNamed(removedSheet)(s2)
  if (!m1 && !m2) return undefined
  if (m1 && m2) return "#REF!"
  const i1 = Option.getOrElse(Arr.findFirstIndex(sheetOrder, isNamed(s1)), () => -1)
  const i2 = Option.getOrElse(Arr.findFirstIndex(sheetOrder, isNamed(s2)), () => -1)
  if (i1 < 0 || i2 < 0) return "#REF!"
  if (m1) {
    const nextIdx = i1 < i2 ? i1 + 1 : i1 - 1
    const next1 = sheetOrder[nextIdx]
    if (next1 === undefined) return "#REF!"
    return nextIdx === i2
      ? `${formatSheetPrefix(s2)}!${refTail}`
      : `${format3dSheetPrefix(next1, s2)}!${refTail}`
  }
  const nextIdx = i2 < i1 ? i2 + 1 : i2 - 1
  const next2 = sheetOrder[nextIdx]
  if (next2 === undefined) return "#REF!"
  return nextIdx === i1
    ? `${formatSheetPrefix(s1)}!${refTail}`
    : `${format3dSheetPrefix(s1, next2)}!${refTail}`
}

const invalidateRemovedSheetRefs = (
  formulaText: string,
  removedSheet: string,
  sheetOrder: ReadonlyArray<string>
): string => {
  const existingSheets = new Set(Arr.map(sheetOrder, Str.toLowerCase))
  return mapFormulaNonStrings(
    formulaText,
    (seg, prevChar) => {
      const input = prevChar.length > 0 ? `${prevChar}${seg}` : seg
      const offset = prevChar.length
      const re =
        /(?:\[[^\]]+\]|(?<=\]))[\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?!(?:\$?[A-Za-z]{1,3}\$?[1-9]\d*(?:\s*:\s*(?:\[[^\]]+\][\p{L}_][\p{L}\p{N}_.]*!)?\$?[A-Za-z]{1,3}\$?[1-9]\d*)?|\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}|\$?[1-9]\d*\s*:\s*\$?[1-9]\d*|#REF!|\\?[\p{L}_][\p{L}\p{N}_.]*)?|(?<![\p{L}\p{N}_.#\]!$:\\])([\p{L}_][\p{L}\p{N}_.]*):([\p{L}_][\p{L}\p{N}_.]*)!(\$?[A-Za-z]{1,3}\$?[1-9]\d*(?:\s*:\s*(?:\$?[A-Za-z]{1,3}\$?[1-9]\d*|#REF!))?|\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}|\$?[1-9]\d*\s*:\s*\$?[1-9]\d*|#REF!|\\?[\p{L}_][\p{L}\p{N}_.]*(?!\())(?![\p{L}\p{N}_.!])|(?<![\p{L}\p{N}_.#\]!$\\])('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!(?:(\$?[A-Za-z]{1,3}\$?[1-9]\d*)(?:(\s*:\s*)(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[A-Za-z]{1,3}\$?[1-9]\d*|#REF!))?|(\$?[A-Za-z]{1,3})(\s*:\s*)(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[A-Za-z]{1,3})|(\$?[1-9]\d*)(\s*:\s*)(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[1-9]\d*)|(#REF!)(?:(\s*:\s*)(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[A-Za-z]{1,3}\$?[1-9]\d*|#REF!))?|(\\?[\p{L}_][\p{L}\p{N}_.]*)(?!\())(?![\p{L}\p{N}_.!])|(?<![\p{L}\p{N}_.#\]])'(?:[^']|'')+'!/gu
      let out = ""
      let last = offset
      re.lastIndex = offset
      for (let m = re.exec(input); m !== null; m = re.exec(input)) {
        out += Str.slice(last, m.index)(input)
        const [
          whole,
          bare3dS1,
          bare3dS2,
          bare3dTail,
          sheet1,
          cell1,
          cellSep,
          cellS2,
          cell2,
          col1,
          colSep,
          colS2,
          col2,
          row1,
          rowSep,
          rowS2,
          row2,
          err1,
          errSep,
          errS2,
          err2,
          name1
        ] = m
        if (bare3dS1 !== undefined && bare3dS2 !== undefined && bare3dTail !== undefined) {
          const isThreeD = isBareSheetPrefix(bare3dS1) &&
            isBareSheetPrefix(bare3dS2) &&
            existingSheets.has(Str.toLowerCase(bare3dS1)) &&
            existingSheets.has(Str.toLowerCase(bare3dS2))
          if (isThreeD) {
            out += shrink3dSpanOnRemove(bare3dS1, bare3dS2, removedSheet, sheetOrder, bare3dTail) ?? whole
          } else {
            out += isNamed(removedSheet)(bare3dS2) ? `${bare3dS1}:#REF!` : whole
          }
        } else if (sheet1 !== undefined) {
          const isQuoted = Str.startsWith("'")(sheet1) && Str.endsWith("'")(sheet1)
          const rawSheet1 = isQuoted ? Str.replaceAll("''", "'")(Str.slice(1, -1)(sheet1)) : sheet1
          const ref1 = cell1 ?? col1 ?? row1 ?? err1 ?? name1!
          const sep = cellSep ?? colSep ?? rowSep ?? errSep ?? ":"
          const sheet2 = cellS2 ?? colS2 ?? rowS2 ?? errS2
          const ref2 = cell2 ?? col2 ?? row2 ?? err2
          const fullTail = ref2 === undefined
            ? ref1
            : sheet2 === undefined
            ? `${ref1}${sep}${ref2}`
            : `${ref1}${sep}${sheet2}!${ref2}`
          if (isQuoted && (Str.includes("[")(rawSheet1) || Str.includes("]")(rawSheet1))) {
            out += whole
          } else if (isQuoted && !isNamed(removedSheet)(rawSheet1) && Str.includes(":")(rawSheet1)) {
            const colonParts = Str.split(":")(rawSheet1)
            const shrunk = colonParts.length === 2 &&
                existingSheets.has(Str.toLowerCase(colonParts[0]!)) &&
                existingSheets.has(Str.toLowerCase(colonParts[1]!))
              ? shrink3dSpanOnRemove(colonParts[0]!, colonParts[1]!, removedSheet, sheetOrder, fullTail)
              : undefined
            out += shrunk ?? whole
          } else {
            const m1 = matchesSheetPrefix(sheet1, removedSheet, false)
            if (ref2 === undefined || sheet2 === undefined) {
              out += m1 ? "#REF!" : whole
            } else {
              const m2 = matchesSheetPrefix(sheet2, removedSheet, false)
              if (m1 && m2) out += "#REF!"
              else if (m1) out += `#REF!${sep}${sheet2}!${ref2}`
              else if (m2) out += `${sheet1}!${ref1}${sep}#REF!`
              else out += whole
            }
          }
        } else {
          out += whole
        }
        last = m.index + whole.length
      }
      return out + Str.slice(last)(input)
    },
    true
  )
}

/**
 * Renames an existing sheet and updates sheet-qualified formulas and defined names.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const renameSheet: {
  (oldName: string, newName: string): (self: Workbook) => Workbook
  (self: Workbook, oldName: string, newName: string): Workbook
} = dual(3, (self: Workbook, oldName: string, newName: string): Workbook => {
  getSheet(self, oldName)
  const taken = self.pipe(sheetNames, Arr.some((n) => isNamed(newName)(n) && !isNamed(oldName)(n)))
  if (taken || !/^(?!')[^[\]:*?/\\]{1,31}(?<!')$/.test(newName)) {
    const message = taken ? `There already is a sheet "${newName}"` : `Excel does not allow the sheet name "${newName}"`
    throw OfficeError.make({ reason: Unsupported.make({ message }) })
  }
  const existingSheets = new Set(self.pipe(sheetNames, Arr.map(Str.toLowerCase)))
  let pkg = self.package
  let touchedFormula = false
  const transform = (t: string) => rewriteFormulaSheetName(t, oldName, newName, existingSheets)
  for (const sName of sheetNames(self)) {
    const { path, xml } = getSheet(self, sName)
    const result = rewriteWorksheetFormulas(pkg, path, xml, transform)
    pkg = result.pkg
    if (result.touchedFormula) touchedFormula = true
  }
  let main = updateChild(root(make(pkg, self.main)), "sheets", [], (sheets) => {
    const parent = sheets ?? el("sheets")
    return withChildren(
      parent,
      Arr.map(
        elements(parent),
        (s) =>
          s.name === "sheet" && isNamed(oldName)(s.attributes.name ?? "") ? withAttributes(s, { name: newName }) : s
      )
    )
  })
  const dn = child(main, "definedNames")
  if (dn !== undefined) {
    const updatedNames = Arr.map(elements(dn), (entry) =>
      entry.name === "definedName"
        ? withChildren(entry, [transform(ownText(entry))])
        : entry)
    main = updateChild(main, "definedNames", [], () => withChildren(dn, updatedNames))
  }
  return recalculate(make(Opc.setXml(pkg, self.main, main), self.main), touchedFormula)
})

/**
 * Removes a sheet and unlinks its worksheet part. Rewrites references to the
 * removed sheet across surviving formulas, validations, conditional formatting,
 * hyperlinks, table formulas, and defined names to `#REF!`, and invalidates the
 * calculation chain. Throws if it is the only remaining sheet or the last
 * visible sheet in the workbook.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const removeSheet: {
  (name: string): (self: Workbook) => Workbook
  (self: Workbook, name: string): Workbook
} = dual(2, (self: Workbook, name: string): Workbook => {
  const { path } = getSheet(self, name)
  const names = sheetNames(self)
  if (names.length <= 1) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: "Cannot remove the only remaining sheet in a workbook" })
    })
  }
  const sheetsEl = child(root(self), "sheets")
  const sheetNodes = sheetsEl === undefined ? [] : childrenNamed(sheetsEl, "sheet")
  const isVisibleSheet = (s: Xml.Element): boolean => {
    const state = s.attributes.state
    return state === undefined || state === "visible"
  }
  const survivingSheets = Arr.filter(sheetNodes, (s) => !isNamed(name)(s.attributes.name ?? ""))
  const firstVisibleIdx = Option.getOrElse(Arr.findFirstIndex(survivingSheets, isVisibleSheet), () => -1)
  if (firstVisibleIdx < 0) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: "Cannot remove the last visible sheet in a workbook" })
    })
  }
  const removedIdx = Option.getOrElse(Arr.findFirstIndex(names, isNamed(name)), () => -1)
  const remainingCount = names.length - 1
  let pkg = Opc.unlink(self.package, self.main, [path])
  const transform = (t: string) => invalidateRemovedSheetRefs(t, name, names)
  for (const sName of names) {
    if (isNamed(name)(sName)) continue
    const surviving = getSheet(self, sName)
    pkg = rewriteWorksheetFormulas(pkg, surviving.path, surviving.xml, transform, true).pkg
  }
  let main = updateChild(root(make(pkg, self.main)), "sheets", [], (sheets) => {
    const parent = sheets ?? el("sheets")
    return withChildren(
      parent,
      Arr.filter(elements(parent), (s) => !(s.name === "sheet" && isNamed(name)(s.attributes.name ?? "")))
    )
  })
  // Clean up localSheetId scoped definedNames and invalidate references to the removed sheet
  const dn = child(main, "definedNames")
  if (dn !== undefined && removedIdx >= 0) {
    const updatedNames = Arr.flatMap(elements(dn), (entry) => {
      if (entry.name !== "definedName") return [entry]
      const rawLocal = entry.attributes.localSheetId
      let nextEntry = entry
      if (rawLocal !== undefined) {
        const localIdx = Number(rawLocal)
        if (Number.isInteger(localIdx)) {
          if (localIdx === removedIdx) return []
          if (localIdx > removedIdx) nextEntry = withAttributes(entry, { localSheetId: String(localIdx - 1) })
        }
      }
      const orig = ownText(nextEntry)
      const updated = transform(orig)
      return [updated === orig ? nextEntry : withChildren(nextEntry, [updated])]
    })
    main = updatedNames.length === 0
      ? withChildren(main, Arr.filter(elements(main), (n) => n.name !== "definedNames"))
      : updateChild(main, "definedNames", [], () => withChildren(dn, updatedNames))
  }
  // Adjust workbookView activeTab so it stays in bounds and points to a visible sheet
  const bv = child(main, "bookViews")
  if (bv !== undefined && removedIdx >= 0) {
    const viewChildren = elements(bv)
    const hasView = Arr.some(viewChildren, (v) => v.name === "workbookView")
    const updatedViews = hasView
      ? Arr.map(viewChildren, (v) => {
        if (v.name !== "workbookView") return v
        const hasExplicit = v.attributes.activeTab !== undefined
        const tab = hasExplicit ? Number(v.attributes.activeTab) : 0
        if (!Number.isInteger(tab)) return v
        const candidate = Math.max(0, tab > removedIdx ? tab - 1 : Math.min(tab, remainingCount - 1))
        const nextTab = survivingSheets[candidate] !== undefined && isVisibleSheet(survivingSheets[candidate]!)
          ? candidate
          : firstVisibleIdx
        if (!hasExplicit && nextTab === 0) return v
        return withAttributes(v, { activeTab: String(nextTab) })
      })
      : firstVisibleIdx > 0
      ? [...viewChildren, el("workbookView", { activeTab: String(firstVisibleIdx) })]
      : viewChildren
    main = updateChild(main, "bookViews", [], () => withChildren(bv, updatedViews))
  } else if (bv === undefined && firstVisibleIdx > 0) {
    main = updateChild(
      main,
      "bookViews",
      [
        "sheets",
        "functionGroups",
        "externalReferences",
        "definedNames",
        "calcPr",
        "oleSize",
        "customWorkbookViews",
        "pivotCaches",
        "smartTagPr",
        "smartTagTypes",
        "webPublishing",
        "fileRecoveryPr",
        "webPublishObjects",
        "extLst"
      ],
      () => el("bookViews", {}, [el("workbookView", { activeTab: String(firstVisibleIdx) })])
    )
  }
  return recalculate(make(Opc.setXml(pkg, self.main, main), self.main), true)
})

/**
 * Sets row heights (in points) and/or hidden flags by 1-based row number.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setRows: {
  (sheet: string, rows: { readonly [row: number]: RowOptions }): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, rows: { readonly [row: number]: RowOptions }): Workbook
} = dual(3, (self: Workbook, sheet: string, specs: { readonly [row: number]: RowOptions }): Workbook => {
  const entries = Arr.map(Record.toEntries(specs), ([k, opts]) => {
    const rowNum = Number(k)
    if (!Number.isInteger(rowNum) || rowNum < 1) {
      throw OfficeError.make({ reason: Unsupported.make({ message: `${k}: row number must be a positive integer` }) })
    }
    if (opts.height !== undefined && (!Number.isFinite(opts.height) || opts.height <= 0)) {
      throw OfficeError.make({ reason: Unsupported.make({ message: `Row ${rowNum}: height must be positive` }) })
    }
    return [rowNum, opts] as const
  })
  if (entries.length === 0) return self
  let workbook = self
  const styleIds = new Map<number, number>()
  for (const [rowNum, opts] of entries) {
    if (opts.style === undefined) continue
    const [next, id] = ensureStyle(workbook, 0, opts.style)
    workbook = next
    styleIds.set(rowNum, id)
  }
  const { path, xml } = getSheet(workbook, sheet)
  const rowMap = new Map(Arr.map(rowsOf(xml), (r) => [r.index, r.element]))
  for (const [rowNum, opts] of entries) {
    const current = rowMap.get(rowNum) ?? el("row", { r: String(rowNum) })
    const styleId = styleIds.get(rowNum)
    const attrs: Record<string, string> = {
      ...current.attributes,
      r: String(rowNum),
      ...(opts.height === undefined ? {} : { ht: String(opts.height), customHeight: "1" }),
      ...(opts.hidden === undefined ? {} : { hidden: opts.hidden ? "1" : "0" }),
      ...(styleId === undefined ? {} : { s: String(styleId), customFormat: "1" })
    }
    rowMap.set(rowNum, withChildren(el("row", attrs), current.children))
  }
  const sorted = sortByIndex(rowMap)
  const next = updateChild(
    xml,
    "sheetData",
    [],
    (data) => withChildren(data ?? el("sheetData"), Arr.map(sorted, (r) => r.element))
  )
  return make(Opc.setXml(workbook.package, path, next), workbook.main)
})

/**
 * Lists merged cell ranges (e.g. `["A1:C1"]`) on a sheet.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const mergedCells: {
  (sheet: string): (self: Workbook) => ReadonlyArray<string>
  (self: Workbook, sheet: string): ReadonlyArray<string>
} = dual(2, (self: Workbook, sheet: string): ReadonlyArray<string> => {
  const { xml } = getSheet(self, sheet)
  const mc = child(xml, "mergeCells")
  return mc === undefined ? [] : Arr.map(childrenNamed(mc, "mergeCell"), (m) => m.attributes.ref ?? "")
})

/**
 * Merges a cell range (e.g. `"A1:C1"`) on a sheet.
 *
 * **Details**
 *
 * The range shows the content and format of its top-left cell. Its border goes around the
 * whole range, also when it is set after merging.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const mergeCells: {
  (sheet: string, range: string): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, range: string): Workbook
} = dual(3, (self: Workbook, sheet: string, range: string): Workbook => {
  const parts = Str.split(":")(range)
  if (parts.length !== 2) {
    throw OfficeError.make({ reason: Unsupported.make({ message: `Invalid merge range "${range}"` }) })
  }
  const a = parseAddress(parts[0]!)
  const b = parseAddress(parts[1]!)
  const minCol = Math.min(a.column, b.column)
  const maxCol = Math.max(a.column, b.column)
  const minRow = Math.min(a.row, b.row)
  const maxRow = Math.max(a.row, b.row)
  const normalized = `${formatAddress(minCol, minRow)}:${formatAddress(maxCol, maxRow)}`
  const { path, xml } = getSheet(self, sheet)
  const existing = mergedCells(self, sheet)
  for (const ref of existing) {
    if (ref === normalized) return self
    const refParts = Str.split(":")(ref)
    if (refParts.length === 1 || refParts.length === 2) {
      const e1 = tryParseAddress(refParts[0]!)
      const e2 = refParts.length === 2 ? tryParseAddress(refParts[1]!) : e1
      if (e1 === undefined || e2 === undefined) continue
      const eMinCol = Math.min(e1.column, e2.column)
      const eMaxCol = Math.max(e1.column, e2.column)
      const eMinRow = Math.min(e1.row, e2.row)
      const eMaxRow = Math.max(e1.row, e2.row)
      if (eMinCol === minCol && eMaxCol === maxCol && eMinRow === minRow && eMaxRow === maxRow) {
        return self
      }
      if (minCol <= eMaxCol && maxCol >= eMinCol && minRow <= eMaxRow && maxRow >= eMinRow) {
        throw OfficeError.make({
          reason: Unsupported.make({ message: `Merge range "${normalized}" overlaps existing merged region "${ref}"` })
        })
      }
    }
  }
  const next = insertSheetChild(
    xml,
    list("mergeCells", ...Arr.map([...existing, normalized], (ref) => el("mergeCell", { ref })))
  )
  const merged = make(Opc.setXml(self.package, path, next), self.main)
  const { border } = stylesOf(self).style(styleIndexAt(xml, minCol, minRow))
  return border === undefined
    ? merged
    : surroundMerge(merged, sheet, { left: minCol, right: maxCol, top: minRow, bottom: maxRow }, border)
})

const validateFreezeSplit = (value: number | undefined, label: string, max: number): number => {
  if (value === undefined) return 0
  if (!Number.isInteger(value) || value < 0 || value > max) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: `Freeze pane ${label} must be an integer between 0 and ${max}, got ${value}`
      })
    })
  }
  return value
}

/**
 * Freezes the top `rows` and/or leftmost `columns` of a sheet.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const freezePanes: {
  (sheet: string, options: { readonly rows?: number | undefined; readonly columns?: number | undefined }): (
    self: Workbook
  ) => Workbook
  (
    self: Workbook,
    sheet: string,
    options: { readonly rows?: number | undefined; readonly columns?: number | undefined }
  ): Workbook
} = dual(
  3,
  (
    self: Workbook,
    sheet: string,
    options: { readonly rows?: number | undefined; readonly columns?: number | undefined }
  ): Workbook => {
    const r = validateFreezeSplit(options.rows, "rows", 1_048_575)
    const c = validateFreezeSplit(options.columns, "columns", 16_383)
    const { path, xml } = getSheet(self, sheet)
    const existingViews = child(xml, "sheetViews")
    const existingView = existingViews === undefined ? undefined : childrenNamed(existingViews, "sheetView")[0]
    const otherViews = existingViews === undefined
      ? []
      : Arr.filter(elements(existingViews), (v) => v !== existingView)
    const viewAttrs = existingView?.attributes ?? { workbookViewId: "0" }
    const otherViewChildren = existingView === undefined
      ? []
      : Arr.filter(elements(existingView), (n) => n.name !== "pane" && n.name !== "selection")
    if (r === 0 && c === 0) {
      if (existingViews === undefined) return self
      const clearedView = el("sheetView", viewAttrs, otherViewChildren)
      const next = insertSheetChild(xml, el("sheetViews", {}, [clearedView, ...otherViews]))
      return make(Opc.setXml(self.package, path, next), self.main)
    }
    const activePane = r > 0 && c > 0 ? "bottomRight" : r > 0 ? "bottomLeft" : "topRight"
    const topLeftCell = formatAddress(c + 1, r + 1)
    const pane = el("pane", {
      ...(c > 0 ? { xSplit: String(c) } : {}),
      ...(r > 0 ? { ySplit: String(r) } : {}),
      topLeftCell,
      activePane,
      state: "frozen"
    })
    const view = el("sheetView", viewAttrs, [
      pane,
      el("selection", { pane: activePane, activeCell: topLeftCell, sqref: topLeftCell }),
      ...otherViewChildren
    ])
    const next = insertSheetChild(xml, el("sheetViews", {}, [view, ...otherViews]))
    return make(Opc.setXml(self.package, path, next), self.main)
  }
)

/**
 * Adds or updates an AutoFilter dropdown over a range (e.g. `"A1:D20"`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setAutoFilter: {
  (sheet: string, range: string): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, range: string): Workbook
} = dual(3, (self: Workbook, sheet: string, range: string): Workbook => {
  const { path, xml } = getSheet(self, sheet)
  const next = insertSheetChild(xml, el("autoFilter", { ref: range }))
  return make(Opc.setXml(self.package, path, next), self.main)
})

/**
 * Lists hyperlinks on a sheet.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const hyperlinks: {
  (sheet: string): (self: Workbook) => ReadonlyArray<{ readonly address: string; readonly url: string }>
  (self: Workbook, sheet: string): ReadonlyArray<{ readonly address: string; readonly url: string }>
} = dual(
  2,
  (self: Workbook, sheet: string): ReadonlyArray<{ readonly address: string; readonly url: string }> => {
    const { path, xml } = getSheet(self, sheet)
    const hl = child(xml, "hyperlinks")
    if (hl === undefined) return []
    const extRels = new Map(Arr.map(Opc.externalRelationships(self.package, path), (rel) => [rel.id, rel.path]))
    return Arr.flatMap(childrenNamed(hl, "hyperlink"), (node) => {
      const id = relationshipId(node)
      const url = id === undefined ? node.attributes.location : extRels.get(id)
      return url === undefined ? [] : [{ address: node.attributes.ref ?? "", url }]
    })
  }
)

const sheetRelsPath = (owner: string): string => {
  const segments = Str.split("/")(owner)
  return Arr.join([...Arr.initNonEmpty(segments), "_rels", `${Arr.lastNonEmpty(segments)}.rels`], "/")
}

const pruneOrphanExternalRels = (
  pkg: Opc.Package,
  sheetPath: string,
  sheetXml: Xml.Element,
  candidateIds: ReadonlyArray<string>
): Opc.Package => {
  if (candidateIds.length === 0) return pkg
  const stillUsed = new Set<string>()
  const collectUsed = (node: Xml.Element): void => {
    const rid = relationshipId(node)
    if (rid !== undefined) stillUsed.add(rid)
    for (const ch of elements(node)) collectUsed(ch)
  }
  collectUsed(sheetXml)
  const orphanIds = Arr.filter(candidateIds, (id) => !stillUsed.has(id))
  if (orphanIds.length === 0) return pkg
  const rPath = sheetRelsPath(sheetPath)
  const rels = Opc.getXml(pkg, rPath)
  if (rels === undefined) return pkg
  const kept = Arr.filter(
    childrenNamed(rels, "Relationship"),
    (r) => !(r.attributes.TargetMode === "External" && Arr.contains(orphanIds, r.attributes.Id ?? ""))
  )
  return Opc.setXml(pkg, rPath, withChildren(rels, kept))
}

/**
 * Attaches an external URL hyperlink to a cell (optionally setting its display text).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setHyperlink: {
  (sheet: string, address: string, url: string, display?: string): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, address: string, url: string, display?: string): Workbook
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Workbook, sheet: string, address: string, url: string, display?: string): Workbook => {
    const { column, row } = parseAddress(address)
    const ref = formatAddress(column, row)
    let wb = display !== undefined
      ? setCells(self, sheet, { [ref]: styled(display, { color: "0563C1", underline: true }) })
      : self
    const { path, xml } = getSheet(wb, sheet)
    const existing = childrenNamed(child(xml, "hyperlinks") ?? el("hyperlinks"), "hyperlink")
    const replaced = Arr.filter(existing, (n) => n.attributes.ref === ref)
    const filtered = Arr.filter(existing, (n) => n.attributes.ref !== ref)
    const [pkgWithNew, relId] = Opc.relateExternal(wb.package, path, "hyperlink", url)
    const added = el("hyperlink", { ref, "r:id": relId, "xmlns:r": relationships })
    const next = insertSheetChild(xml, el("hyperlinks", {}, [...filtered, added]))
    const candidateIds = Arr.flatMap(replaced, (n) => {
      const oldId = relationshipId(n)
      return oldId !== undefined && oldId !== relId ? [oldId] : []
    })
    const nextPkg = pruneOrphanExternalRels(Opc.setXml(pkgWithNew, path, next), path, next, candidateIds)
    return make(nextPkg, wb.main)
  }
)

/**
 * Lists cell comments on a sheet.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const comments: {
  (
    sheet: string
  ): (self: Workbook) => ReadonlyArray<{ readonly address: string; readonly author: string; readonly text: string }>
  (
    self: Workbook,
    sheet: string
  ): ReadonlyArray<{ readonly address: string; readonly author: string; readonly text: string }>
} = dual(
  2,
  (
    self: Workbook,
    sheet: string
  ): ReadonlyArray<{ readonly address: string; readonly author: string; readonly text: string }> => {
    const { path } = getSheet(self, sheet)
    const commentPath = Opc.related(self.package, path, "comments")[0]
    const xml = commentPath === undefined ? undefined : Opc.getXml(self.package, commentPath)
    if (xml === undefined) return []
    const authors = Arr.map(childrenNamed(child(xml, "authors") ?? el("authors"), "author"), ownText)
    const commentList = child(xml, "commentList")
    if (commentList === undefined) return []
    return Arr.map(childrenNamed(commentList, "comment"), (c) => ({
      address: c.attributes.ref ?? "",
      author: authors[Number(c.attributes.authorId ?? 0)] ?? "",
      text: stringOf(child(c, "text"))
    }))
  }
)

/**
 * Adds or updates a cell comment on a sheet (`xl/comments*.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setComment: {
  (sheet: string, address: string, text: string, author?: string): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, address: string, text: string, author?: string): Workbook
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Workbook, sheet: string, address: string, text: string, author = "Author"): Workbook => {
    const { column, row } = parseAddress(address)
    const ref = formatAddress(column, row)
    const { path } = getSheet(self, sheet)
    const existingPath = Opc.related(self.package, path, "comments")[0]
    const targetPath = existingPath ?? Opc.freePath(self.package, "xl/comments")
    const pkg = Opc.updateRelated(self.package, path, {
      path: targetPath,
      type: "comments",
      contentType: sheetType("comments"),
      initial: el("comments", { xmlns: namespace }, [el("authors"), el("commentList")]),
      update: (xml) => {
        const authorsList = Arr.map(childrenNamed(child(xml, "authors") ?? el("authors"), "author"), ownText)
        let authorId = authorsList.indexOf(author)
        const nextAuthors = authorId === -1
          ? (authorId = authorsList.length, [...authorsList, author])
          : authorsList
        const existingComments = childrenNamed(child(xml, "commentList") ?? el("commentList"), "comment")
        const kept = Arr.filter(existingComments, (c) => c.attributes.ref !== ref)
        const added = el("comment", { ref, authorId: String(authorId) }, [
          el("text", {}, [el("r", {}, [el("t", /^\s|\s$/.test(text) ? { "xml:space": "preserve" } : {}, [text])])])
        ])
        return el("comments", { xmlns: namespace }, [
          el("authors", {}, Arr.map(nextAuthors, (a) => el("author", {}, [a]))),
          el("commentList", {}, [...kept, added])
        ])
      }
    })
    return make(pkg, self.main)
  }
)

const cfvoContainers = new Set(["dataBar", "colorScale", "iconSet"])

const rewriteCfRule = (
  rule: Xml.Element,
  transform: (formula: string) => string
): readonly [Xml.Element, boolean] => {
  let changed = false
  const ruleChildren = Arr.map(elements(rule), (rc) => {
    if (rc.name === "formula") {
      const orig = ownText(rc)
      const updated = transform(orig)
      if (updated === orig) return rc
      changed = true
      return withChildren(rc, [updated])
    }
    if (cfvoContainers.has(rc.name)) {
      let containerChanged = false
      const subChildren = Arr.map(elements(rc), (sub) => {
        if (sub.name !== "cfvo" || sub.attributes.val === undefined) return sub
        const orig = sub.attributes.val
        const updated = transform(orig)
        if (updated === orig) return sub
        containerChanged = true
        changed = true
        return withAttributes(sub, { val: updated })
      })
      return containerChanged ? withChildren(rc, subChildren) : rc
    }
    return rc
  })
  return [changed ? withChildren(rule, ruleChildren) : rule, changed] as const
}

const formatInlineListValidation = (values: ReadonlyArray<string>): string => {
  if (values.length === 0) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: "Inline list validation requires at least one choice"
      })
    })
  }
  const escaped = Arr.map(values, (v) => {
    if (Str.includes(",")(v) || Str.includes("\r")(v) || Str.includes("\n")(v)) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message:
            `Inline list validation choice "${v}" cannot contain commas or line breaks; pass a cell range formula such as "=Sheet1!$A$1:$A$10" instead`
        })
      })
    }
    return Str.replaceAll("\"", "\"\"")(v)
  })
  const joined = Arr.join(escaped, ",")
  if (joined.length > 255) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message:
          `Inline list validation exceeds Excel's 255-character limit (${joined.length} characters); pass a cell range formula such as "=Sheet1!$A$1:$A$10" instead`
      })
    })
  }
  return `"${joined}"`
}

/**
 * Adds a data validation rule (dropdown list or numeric/date bounds) to a sheet.
 *
 * **Details**
 *
 * Inline list arrays must be non-empty, contain no commas or line breaks, and
 * fit within Excel's 255-character limit when joined; otherwise an `OfficeError`
 * (`Unsupported`) is thrown — pass a cell range formula (e.g. `"=Sheet1!$A$1:$A$10"`)
 * for larger or comma-containing lists.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const addDataValidation: {
  (sheet: string, rule: DataValidation): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, rule: DataValidation): Workbook
} = dual(3, (self: Workbook, sheet: string, rule: DataValidation): Workbook => {
  const { path, xml } = getSheet(self, sheet)
  const existingContainer = child(xml, "dataValidations")
  const existing = existingContainer === undefined ? [] : childrenNamed(existingContainer, "dataValidation")
  const baseAttrs: Record<string, string> = {
    type: rule.type,
    sqref: rule.range,
    allowBlank: rule.allowBlank === false ? "0" : "1",
    showInputMessage: rule.prompt !== undefined || rule.promptTitle !== undefined ? "1" : "0",
    showErrorMessage: rule.error !== undefined || rule.errorTitle !== undefined ? "1" : "0",
    ...(rule.promptTitle === undefined ? {} : { promptTitle: rule.promptTitle }),
    ...(rule.prompt === undefined ? {} : { prompt: rule.prompt }),
    ...(rule.errorTitle === undefined ? {} : { errorTitle: rule.errorTitle }),
    ...(rule.error === undefined ? {} : { error: rule.error })
  }
  const node = rule.type === "list"
    ? el(
      "dataValidation",
      baseAttrs,
      [
        el("formula1", {}, [
          typeof rule.values === "string"
            ? rule.values
            : formatInlineListValidation(rule.values)
        ])
      ]
    )
    : el(
      "dataValidation",
      { ...baseAttrs, operator: rule.operator ?? (rule.max !== undefined ? "between" : "greaterThanOrEqual") },
      [
        el("formula1", {}, [String(rule.min)]),
        ...(rule.max === undefined ? [] : [el("formula2", {}, [String(rule.max)])])
      ]
    )
  const validations = [...existing, node]
  const container = existingContainer === undefined
    ? el("dataValidations", { count: String(validations.length) }, validations)
    : withChildren(withAttributes(existingContainer, { count: String(validations.length) }), validations)
  const next = insertSheetChild(xml, container)
  return make(Opc.setXml(self.package, path, next), self.main)
})

const ensureDxf = (
  workbook: Workbook,
  style: Pick<CellStyle, "bold" | "italic" | "color" | "fill">
): readonly [Workbook, number] => {
  let dxfId = 0
  const pkg = Opc.updateRelated(workbook.package, workbook.main, {
    path: "xl/styles.xml",
    type: "styles",
    contentType: sheetType("styles"),
    initial: emptyStyles,
    update: (styles) => {
      const children: Array<Xml.Element> = []
      if (style.bold === true || style.italic === true || style.color !== undefined) {
        children.push(
          el("font", {}, [
            ...(style.bold === true ? [el("b")] : []),
            ...(style.italic === true ? [el("i")] : []),
            ...(style.color === undefined ? [] : [el("color", { rgb: `FF${style.color}` })])
          ])
        )
      }
      if (style.fill !== undefined) {
        children.push(
          el("fill", {}, [
            el("patternFill", { patternType: "solid" }, [el("bgColor", { rgb: `FF${style.fill}` })])
          ])
        )
      }
      const dxf = el("dxf", {}, children)
      const [next, id] = intern(styles, "dxfs", dxf)
      dxfId = id
      return next
    }
  })
  return [make(pkg, workbook.main), dxfId]
}

/**
 * Adds a conditional formatting rule (`cellIs`, `expression`, `colorScale`, or `dataBar`) to a sheet.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const addConditionalFormat: {
  (sheet: string, rule: ConditionalFormat): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, rule: ConditionalFormat): Workbook
} = dual(3, (self: Workbook, sheet: string, rule: ConditionalFormat): Workbook => {
  const { path, xml } = getSheet(self, sheet)
  let maxPriority = 0
  for (const cfBlock of childrenNamed(xml, "conditionalFormatting")) {
    for (const cfRuleEl of childrenNamed(cfBlock, "cfRule")) {
      const p = Number(cfRuleEl.attributes.priority)
      if (Number.isInteger(p) && p > maxPriority) maxPriority = p
    }
  }
  const extLst = child(xml, "extLst")
  if (extLst !== undefined) {
    for (const cfRuleEl of descendants(extLst, "x14:cfRule")) {
      const p = Number(cfRuleEl.attributes.priority)
      if (Number.isInteger(p) && p > maxPriority) maxPriority = p
    }
  }
  const priority = String(maxPriority + 1)
  let wb = self
  let cfRule: Xml.Element
  if (rule.type === "cellIs") {
    const [nextWb, dxfId] = ensureDxf(wb, rule.style)
    wb = nextWb
    cfRule = el(
      "cfRule",
      { type: "cellIs", dxfId: String(dxfId), priority, operator: rule.operator },
      [
        el("formula", {}, [String(rule.formula)]),
        ...(rule.formula2 === undefined ? [] : [el("formula", {}, [String(rule.formula2)])])
      ]
    )
  } else if (rule.type === "expression") {
    const [nextWb, dxfId] = ensureDxf(wb, rule.style)
    wb = nextWb
    cfRule = el("cfRule", { type: "expression", dxfId: String(dxfId), priority }, [
      el("formula", {}, [Str.replace(/^=/, "")(rule.formula)])
    ])
  } else if (rule.type === "colorScale") {
    const cfvos = rule.colors.length === 2
      ? [el("cfvo", { type: "min" }), el("cfvo", { type: "max" })]
      : [el("cfvo", { type: "min" }), el("cfvo", { type: "percentile", val: "50" }), el("cfvo", { type: "max" })]
    cfRule = el("cfRule", { type: "colorScale", priority }, [
      el("colorScale", {}, [...cfvos, ...Arr.map(rule.colors, (c) => el("color", { rgb: `FF${c}` }))])
    ])
  } else {
    cfRule = el("cfRule", { type: "dataBar", priority }, [
      el("dataBar", {}, [
        el("cfvo", { type: "min" }),
        el("cfvo", { type: "max" }),
        el("color", { rgb: `FF${rule.color}` })
      ])
    ])
  }
  const cf = el("conditionalFormatting", { sqref: rule.range }, [cfRule])
  const next = insertSheetChild(xml, cf, false)
  return make(Opc.setXml(wb.package, path, next), wb.main)
})

const paperSizeCodes = { letter: "1", legal: "5", a4: "9" } as const

/**
 * Configures print orientation, paper size, fit-to-page scaling, and margins (in inches).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setPrintSetup: {
  (sheet: string, setup: PrintSetup): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, setup: PrintSetup): Workbook
} = dual(3, (self: Workbook, sheet: string, setup: PrintSetup): Workbook => {
  const { path, xml } = getSheet(self, sheet)
  let next = xml
  if (setup.fitToWidth !== undefined || setup.fitToHeight !== undefined) {
    const existingPr = child(next, "sheetPr") ?? el("sheetPr")
    const pr = updateChild(existingPr, "pageSetUpPr", [], () => el("pageSetUpPr", { fitToPage: "1" }))
    next = insertSheetChild(next, pr)
  }
  if (setup.margins !== undefined) {
    const m = setup.margins
    next = insertSheetChild(
      next,
      el("pageMargins", {
        left: String(m.left ?? 0.7),
        right: String(m.right ?? 0.7),
        top: String(m.top ?? 0.75),
        bottom: String(m.bottom ?? 0.75),
        header: String(m.header ?? 0.3),
        footer: String(m.footer ?? 0.3)
      })
    )
  }
  const pageSetupAttrs: Record<string, string> = {
    ...(setup.paperSize === undefined ? {} : { paperSize: paperSizeCodes[setup.paperSize] }),
    ...(setup.orientation === undefined ? {} : { orientation: setup.orientation }),
    ...(setup.fitToWidth === undefined ? {} : { fitToWidth: String(setup.fitToWidth) }),
    ...(setup.fitToHeight === undefined ? {} : { fitToHeight: String(setup.fitToHeight) })
  }
  if (Record.keys(pageSetupAttrs).length > 0) {
    const current = child(next, "pageSetup")
    next = insertSheetChild(next, withAttributes(current ?? el("pageSetup"), pageSetupAttrs))
  }
  return make(Opc.setXml(self.package, path, next), self.main)
})

const mapFormulaNonStrings = (
  formulaText: string,
  f: (segment: string, prevChar: string) => string,
  skipBrackets = false
): string => {
  let out = ""
  let i = 0
  let prevChar = ""
  while (i < formulaText.length) {
    if (formulaText[i] === "\"") {
      let j = i + 1
      while (j < formulaText.length) {
        if (formulaText[j] === "\"") {
          if (formulaText[j + 1] === "\"") {
            j += 2
            continue
          }
          j++
          break
        }
        j++
      }
      out += Str.slice(i, j)(formulaText)
      prevChar = "\""
      i = j
      continue
    }
    if (skipBrackets && formulaText[i] === "[") {
      let j = i + 1
      let depth = 1
      while (j < formulaText.length && depth > 0) {
        const c = formulaText[j]!
        if (c === "'" && j + 1 < formulaText.length) {
          j += 2
          continue
        }
        if (c === "[") depth++
        else if (c === "]") depth--
        j++
      }
      const afterBracket = Str.slice(j)(formulaText)
      if (!/^[\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?!/u.test(afterBracket)) {
        out += Str.slice(i, j)(formulaText)
        prevChar = "]"
        i = j
        continue
      }
    }
    let j = i
    while (j < formulaText.length) {
      const c = formulaText[j]!
      if (c === "\"") break
      if (c === "'") {
        // Keep single-quoted sheet prefixes intact inside the same segment
        j++
        while (j < formulaText.length) {
          if (formulaText[j] === "'") {
            if (formulaText[j + 1] === "'") {
              j += 2
              continue
            }
            j++
            break
          }
          j++
        }
        continue
      }
      if (skipBrackets && c === "[") {
        let k = j + 1
        let depth = 1
        while (k < formulaText.length && depth > 0) {
          const bc = formulaText[k]!
          if (bc === "'" && k + 1 < formulaText.length) {
            k += 2
            continue
          }
          if (bc === "[") depth++
          else if (bc === "]") depth--
          k++
        }
        const afterBracket = Str.slice(k)(formulaText)
        if (/^[\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?!/u.test(afterBracket)) {
          j = k
          continue
        }
        break
      }
      j++
    }
    const seg = Str.slice(i, j)(formulaText)
    out += f(seg, prevChar)
    prevChar = seg.length > 0 ? seg[seg.length - 1]! : prevChar
    i = j
  }
  return out
}

const matchesSheetPrefix = (sheetRaw: string | undefined, targetSheet: string, sameSheet: boolean): boolean => {
  if (sheetRaw === undefined) return sameSheet
  if (Str.startsWith("[")(sheetRaw)) return false
  const unquoted = Str.startsWith("'")(sheetRaw) && Str.endsWith("'")(sheetRaw)
    ? Str.replaceAll("''", "'")(Str.slice(1, -1)(sheetRaw))
    : sheetRaw
  if (Str.includes("[")(unquoted) || Str.includes("]")(unquoted) || Str.includes(":")(unquoted)) return false
  return isNamed(targetSheet)(unquoted)
}

const shiftSingleCell = (
  prefix: string,
  colAbs: string,
  col: number,
  rowAbs: string,
  row: number,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number,
  original: string
): string => {
  const colDeleted = colDelta < 0 && col >= colFrom && col < colFrom - colDelta
  const rowDeleted = rowDelta < 0 && row >= rowFrom && row < rowFrom - rowDelta
  if (colDeleted || rowDeleted) return "#REF!"
  const nextCol = colDelta !== 0 && col >= colFrom ? col + colDelta : col
  const nextRow = rowDelta !== 0 && row >= rowFrom ? row + rowDelta : row
  if (nextCol < 1 || nextRow < 1 || nextCol > maxExcelColumn || nextRow > maxExcelRow) return "#REF!"
  if (nextCol === col && nextRow === row) return original
  return `${prefix}${colAbs}${columnName(nextCol)}${rowAbs}${nextRow}`
}

// Excel built-in function names that match cell-reference syntax (1-3 letters + digits)
const spacedExcelFunctions = new Set(["LOG10", "LOG2"])

const makeFormulaRefRegex = (): RegExp =>
  /(?<![\p{L}\p{N}_.!'[\]\\])(?:(?:\[[^\]]+\][\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?!(?:\$?[A-Za-z]{1,3}\$?[1-9]\d*(?:\s*:\s*(?:\[[^\]]+\][\p{L}_][\p{L}\p{N}_.]*!)?\$?[A-Za-z]{1,3}\$?[1-9]\d*)?|\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}|\$?[1-9]\d*\s*:\s*\$?[1-9]\d*)|[\p{L}_][\p{L}\p{N}_.]*:[\p{L}_][\p{L}\p{N}_.]*!(?:\$?[A-Za-z]{1,3}\$?[1-9]\d*\s*:\s*\$?[A-Za-z]{1,3}\$?[1-9]\d*|\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}|\$?[1-9]\d*\s*:\s*\$?[1-9]\d*)|(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(?:(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)(?:(\s*:\s*)(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*))?|(\$?)([A-Za-z]{1,3})(\s*:\s*)(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?)([A-Za-z]{1,3})|(\$?)([1-9]\d*)(\s*:\s*)(?:('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?)([1-9]\d*))|[\p{L}_][\p{L}\p{N}_.]*:[\p{L}_][\p{L}\p{N}_.]*!\$?[A-Za-z]{1,3}\$?[1-9]\d*)(?![\p{L}\p{N}_.!(])|'(?:[^']|'')+'!|\[[^\]]+\][\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?!)/gu

const expandSharedFormulaSegment = (
  seg: string,
  prevChar: string,
  dRow: number,
  dCol: number
): string => {
  if (dRow === 0 && dCol === 0) return seg
  const input = prevChar.length > 0 ? `${prevChar}${seg}` : seg
  const offset = prevChar.length
  const re = makeFormulaRefRegex()
  let out = ""
  let last = offset
  re.lastIndex = offset
  for (let m = re.exec(input); m !== null; m = re.exec(input)) {
    out += Str.slice(last, m.index)(input)
    const [
      whole,
      sheet1Raw,
      col1Abs,
      col1Str,
      row1Abs,
      row1Str,
      cellSep,
      sheet2CellRaw,
      col2Abs,
      col2Str,
      row2Abs,
      row2Str,
      wc1Abs,
      wc1Str,
      colSep,
      sheet2ColRaw,
      wc2Abs,
      wc2Str,
      wr1Abs,
      wr1Str,
      rowSep,
      sheet2RowRaw,
      wr2Abs,
      wr2Str
    ] = m
    if (col1Str === undefined && wc1Str === undefined && wr1Str === undefined) {
      // Unquoted external workbook (`[1]Sheet1!A1`) or unquoted 3-D (`Jan:Mar!A1`) ref:
      // preserve the workbook/sheet prefix through `!` and offset the trailing coordinate ref.
      const bangIdx = Option.getOrUndefined(Str.indexOf("!")(whole))
      if (bangIdx !== undefined && bangIdx + 1 < whole.length && !Str.startsWith("'")(whole)) {
        const prefix = Str.slice(0, bangIdx + 1)(whole)
        const suffix = Str.slice(bangIdx + 1)(whole)
        out += `${prefix}${expandSharedFormulaSegment(suffix, "", dRow, dCol)}`
      } else {
        out += whole
      }
      last = m.index + whole.length
      continue
    }
    const prefix1 = sheet1Raw === undefined ? "" : `${sheet1Raw}!`
    if (wc1Str !== undefined && wc2Str !== undefined) {
      const c1 = tryParseExcelColumn(wc1Str)
      const c2 = tryParseExcelColumn(wc2Str)
      if (c1 === undefined || c2 === undefined) {
        out += whole
      } else {
        const nc1 = wc1Abs === "$" ? c1 : c1 + dCol
        const nc2 = wc2Abs === "$" ? c2 : c2 + dCol
        if (
          !Num.between(nc1, { minimum: 1, maximum: maxExcelColumn }) ||
          !Num.between(nc2, { minimum: 1, maximum: maxExcelColumn })
        ) {
          out += "#REF!"
        } else {
          const prefix2 = sheet2ColRaw === undefined ? "" : `${sheet2ColRaw}!`
          out += `${prefix1}${wc1Abs}${columnName(nc1)}${colSep ?? ":"}${prefix2}${wc2Abs}${columnName(nc2)}`
        }
      }
    } else if (wr1Str !== undefined && wr2Str !== undefined) {
      const r1 = tryParseExcelRow(wr1Str)
      const r2 = tryParseExcelRow(wr2Str)
      if (r1 === undefined || r2 === undefined) {
        out += whole
      } else {
        const nr1 = wr1Abs === "$" ? r1 : r1 + dRow
        const nr2 = wr2Abs === "$" ? r2 : r2 + dRow
        if (
          !Num.between(nr1, { minimum: 1, maximum: maxExcelRow }) ||
          !Num.between(nr2, { minimum: 1, maximum: maxExcelRow })
        ) {
          out += "#REF!"
        } else {
          const prefix2 = sheet2RowRaw === undefined ? "" : `${sheet2RowRaw}!`
          out += `${prefix1}${wr1Abs}${nr1}${rowSep ?? ":"}${prefix2}${wr2Abs}${nr2}`
        }
      }
    } else {
      const col1 = tryParseExcelColumn(col1Str!)
      const row1 = tryParseExcelRow(row1Str!)
      const isSpacedFunctionCall = sheet1Raw === undefined &&
        col1Abs === "" &&
        row1Abs === "" &&
        col2Str === undefined &&
        spacedExcelFunctions.has(Str.toUpperCase(`${col1Str!}${row1Str!}`)) &&
        /^\s+\(/.test(Str.slice(m.index + whole.length)(input))
      if (col1 === undefined || row1 === undefined || isSpacedFunctionCall) {
        // Out-of-grid sheet name in an unquoted 3-D single-cell ref (e.g. `YTD1:Last!A1`)
        if (
          !isSpacedFunctionCall &&
          sheet1Raw === undefined &&
          sheet2CellRaw !== undefined &&
          col2Str !== undefined &&
          row2Str !== undefined
        ) {
          const bangIdx = Option.getOrUndefined(Str.indexOf("!")(whole))
          if (bangIdx !== undefined && bangIdx + 1 < whole.length) {
            out += `${Str.slice(0, bangIdx + 1)(whole)}${
              expandSharedFormulaSegment(Str.slice(bangIdx + 1)(whole), "", dRow, dCol)
            }`
          } else {
            out += whole
          }
        } else {
          out += whole
        }
      } else if (col2Str !== undefined && row2Str !== undefined) {
        const col2 = tryParseExcelColumn(col2Str)
        const row2 = tryParseExcelRow(row2Str)
        if (col2 === undefined || row2 === undefined) {
          out += whole
        } else {
          const nc1 = col1Abs === "$" ? col1 : col1 + dCol
          const nr1 = row1Abs === "$" ? row1 : row1 + dRow
          const nc2 = col2Abs === "$" ? col2 : col2 + dCol
          const nr2 = row2Abs === "$" ? row2 : row2 + dRow
          if (
            !Num.between(nc1, { minimum: 1, maximum: maxExcelColumn }) ||
            !Num.between(nc2, { minimum: 1, maximum: maxExcelColumn }) ||
            !Num.between(nr1, { minimum: 1, maximum: maxExcelRow }) ||
            !Num.between(nr2, { minimum: 1, maximum: maxExcelRow })
          ) {
            out += "#REF!"
          } else {
            const prefix2 = sheet2CellRaw === undefined ? "" : `${sheet2CellRaw}!`
            out += `${prefix1}${col1Abs}${columnName(nc1)}${row1Abs}${nr1}${cellSep ?? ":"}${prefix2}${col2Abs}${
              columnName(nc2)
            }${row2Abs}${nr2}`
          }
        }
      } else {
        const nc1 = col1Abs === "$" ? col1 : col1 + dCol
        const nr1 = row1Abs === "$" ? row1 : row1 + dRow
        if (
          !Num.between(nc1, { minimum: 1, maximum: maxExcelColumn }) ||
          !Num.between(nr1, { minimum: 1, maximum: maxExcelRow })
        ) {
          out += "#REF!"
        } else {
          out += `${prefix1}${col1Abs}${columnName(nc1)}${row1Abs}${nr1}`
        }
      }
    }
    last = m.index + whole.length
  }
  return out + Str.slice(last)(input)
}

const expandSharedFormula = (masterFormula: string, dRow: number, dCol: number): string =>
  dRow === 0 && dCol === 0
    ? masterFormula
    : mapFormulaNonStrings(
      masterFormula,
      (seg, prevChar) => expandSharedFormulaSegment(seg, prevChar, dRow, dCol),
      true
    )

const maxExpandedFormulaChars = 10_000_000
const formulaBudgetPerCell = 256

interface FormulaExpansionBudget {
  chars: number
  readonly limit: number
}

const makeFormulaExpansionBudget = (formulaCellCount = 0): FormulaExpansionBudget => {
  const limit = Math.max(maxExpandedFormulaChars, formulaCellCount * formulaBudgetPerCell)
  return { chars: limit, limit }
}

const normalizeSharedIndex = (si: string): string => /^\d+$/.test(si) ? String(Number(si)) : si

interface SharedMaster {
  readonly row: number
  readonly col: number
  readonly formula: string
  readonly hasRef: boolean
  readonly cache: Map<string, string>
}

const collectSharedMasters = (sheetXml: Xml.Element): ReadonlyMap<string, SharedMaster> => {
  const masters = new Map<string, SharedMaster>()
  for (const r of rowsOf(sheetXml)) {
    for (const c of cellsOf(r.element)) {
      const f = child(c.element, "f")
      if (f === undefined || f.attributes.t !== "shared" || f.attributes.si === undefined) continue
      const text = ownText(f)
      if (text.length === 0) continue
      const key = normalizeSharedIndex(f.attributes.si)
      const hasRef = f.attributes.ref !== undefined
      const existing = masters.get(key)
      // Prefer the explicit `ref` master; never let a later non-`ref` follower overwrite a master
      if (existing === undefined || (!existing.hasRef && hasRef)) {
        masters.set(key, { row: r.index, col: c.index, formula: text, hasRef, cache: new Map() })
      }
    }
  }
  return masters
}

const resolveCellFormula = (
  masters: ReadonlyMap<string, SharedMaster>,
  f: Xml.Element,
  row: number,
  col: number,
  budget?: FormulaExpansionBudget
): string => {
  const text = ownText(f)
  if (f.attributes.t !== "shared" || f.attributes.si === undefined) return text
  const master = masters.get(normalizeSharedIndex(f.attributes.si))
  if (master === undefined) return text
  const dRow = row - master.row
  const dCol = col - master.col
  if (dRow === 0 && dCol === 0) return master.formula
  const cacheKey = `${dRow},${dCol}`
  const cached = master.cache.get(cacheKey)
  if (cached !== undefined) return cached
  if (budget !== undefined && master.formula.length > budget.chars) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: `Shared formula expansion exceeds the maximum character budget (${budget.limit})`
      })
    })
  }
  const expanded = expandSharedFormula(master.formula, dRow, dCol)
  if (budget !== undefined) {
    if (expanded.length > budget.chars) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `Shared formula expansion exceeds the maximum character budget (${budget.limit})`
        })
      })
    }
    budget.chars -= expanded.length
  }
  master.cache.set(cacheKey, expanded)
  return expanded
}

const clearCellCachedValue = (cellEl: Xml.Element): Xml.Element => {
  const nextAttrs = Record.filter(cellEl.attributes, (_v, k) => k !== "t")
  const nextChildren = Arr.filter(elements(cellEl), (ch) => ch.name !== "v")
  return el(cellEl.name, nextAttrs, nextChildren)
}

const standaloneFormulaElement = (f: Xml.Element, formulaText: string): Xml.Element =>
  el(
    "f",
    Record.filter(f.attributes, (_v, k) => k !== "t" && k !== "si" && k !== "ref"),
    [formulaText]
  )

const shiftColsElement = (colsEl: Xml.Element, colFrom: number, colDelta: number): Xml.Element | undefined => {
  if (colDelta === 0) return colsEl
  const shifted = Arr.flatMap(childrenNamed(colsEl, "col"), (colEl): ReadonlyArray<Xml.Element> => {
    const min = Number(colEl.attributes.min)
    const max = Number(colEl.attributes.max)
    if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || max < min) return [colEl]
    if (colDelta > 0) {
      if (max < colFrom) return [colEl]
      if (min >= colFrom) {
        const nextMin = min + colDelta
        if (nextMin > maxExcelColumn) return []
        return [withAttributes(colEl, { min: String(nextMin), max: String(Math.min(maxExcelColumn, max + colDelta)) })]
      }
      // Spans across insertion: split into left surviving range and right shifted range
      const left = withAttributes(colEl, { min: String(min), max: String(colFrom - 1) })
      const rightMin = colFrom + colDelta
      if (rightMin > maxExcelColumn) return [left]
      const right = withAttributes(colEl, {
        min: String(rightMin),
        max: String(Math.min(maxExcelColumn, max + colDelta))
      })
      return [left, right]
    }
    const nextRange = shiftBoundedAxisRange(min, max, colFrom, colDelta, maxExcelColumn)
    if (nextRange === undefined) return []
    return [withAttributes(colEl, { min: String(nextRange[0]), max: String(nextRange[1]) })]
  })
  return shifted.length === 0 ? undefined : withChildren(colsEl, shifted)
}

const shiftFormulaSegment = (
  seg: string,
  prevChar: string,
  targetSheet: string,
  sameSheet: boolean,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number
): string => {
  const input = prevChar.length > 0 ? `${prevChar}${seg}` : seg
  const offset = prevChar.length
  const re = makeFormulaRefRegex()
  let out = ""
  let last = offset
  re.lastIndex = offset
  for (let m = re.exec(input); m !== null; m = re.exec(input)) {
    out += Str.slice(last, m.index)(input)
    const [
      whole,
      sheet1Raw,
      col1Abs,
      col1Str,
      row1Abs,
      row1Str,
      cellSep,
      sheet2CellRaw,
      col2Abs,
      col2Str,
      row2Abs,
      row2Str,
      wc1Abs,
      wc1Str,
      colSep,
      sheet2ColRaw,
      wc2Abs,
      wc2Str,
      wr1Abs,
      wr1Str,
      rowSep,
      sheet2RowRaw,
      wr2Abs,
      wr2Str
    ] = m
    // External workbook ref or unquoted 3-D sheet range — preserve verbatim
    if (col1Str === undefined && wc1Str === undefined && wr1Str === undefined) {
      out += whole
      last = m.index + whole.length
      continue
    }
    const matches1 = matchesSheetPrefix(sheet1Raw, targetSheet, sameSheet)
    const prefix1 = sheet1Raw === undefined ? "" : `${sheet1Raw}!`
    if (wc1Str !== undefined && wc2Str !== undefined) {
      const c1 = tryParseExcelColumn(wc1Str)
      const c2 = tryParseExcelColumn(wc2Str)
      const matches2 = sheet2ColRaw === undefined
        ? matches1
        : matchesSheetPrefix(sheet2ColRaw, targetSheet, sameSheet)
      if (c1 === undefined || c2 === undefined || !matches1 || !matches2) {
        out += whole
      } else {
        const prefix2 = sheet2ColRaw === undefined ? "" : `${sheet2ColRaw}!`
        const cols = shiftAxisRange(Math.min(c1, c2), Math.max(c1, c2), colFrom, colDelta)
        if (cols === undefined || cols[0] > maxExcelColumn) {
          out += "#REF!"
        } else {
          const clampedEnd = Math.min(cols[1], maxExcelColumn)
          const [nc1, nc2] = c1 <= c2 ? [cols[0], clampedEnd] : [clampedEnd, cols[0]]
          out += `${prefix1}${wc1Abs}${columnName(nc1)}${colSep ?? ":"}${prefix2}${wc2Abs}${columnName(nc2)}`
        }
      }
    } else if (wr1Str !== undefined && wr2Str !== undefined) {
      const r1 = tryParseExcelRow(wr1Str)
      const r2 = tryParseExcelRow(wr2Str)
      const matches2 = sheet2RowRaw === undefined
        ? matches1
        : matchesSheetPrefix(sheet2RowRaw, targetSheet, sameSheet)
      if (r1 === undefined || r2 === undefined || !matches1 || !matches2) {
        out += whole
      } else {
        const prefix2 = sheet2RowRaw === undefined ? "" : `${sheet2RowRaw}!`
        const rows = shiftAxisRange(Math.min(r1, r2), Math.max(r1, r2), rowFrom, rowDelta)
        if (rows === undefined || rows[0] > maxExcelRow) {
          out += "#REF!"
        } else {
          const clampedEnd = Math.min(rows[1], maxExcelRow)
          const [nr1, nr2] = r1 <= r2 ? [rows[0], clampedEnd] : [clampedEnd, rows[0]]
          out += `${prefix1}${wr1Abs}${nr1}${rowSep ?? ":"}${prefix2}${wr2Abs}${nr2}`
        }
      }
    } else {
      const col1 = tryParseExcelColumn(col1Str!)
      const row1 = tryParseExcelRow(row1Str!)
      const isSpacedFunctionCall = sheet1Raw === undefined &&
        col1Abs === "" &&
        row1Abs === "" &&
        col2Str === undefined &&
        spacedExcelFunctions.has(Str.toUpperCase(`${col1Str!}${row1Str!}`)) &&
        /^\s+\(/.test(Str.slice(m.index + whole.length)(input))
      if (col1 === undefined || row1 === undefined || isSpacedFunctionCall) {
        out += whole
      } else if (col2Str !== undefined && row2Str !== undefined) {
        const col2 = tryParseExcelColumn(col2Str)
        const row2 = tryParseExcelRow(row2Str)
        const matches2 = sheet2CellRaw === undefined
          ? matches1
          : matchesSheetPrefix(sheet2CellRaw, targetSheet, sameSheet)
        if (col2 === undefined || row2 === undefined || !matches1 || !matches2) {
          out += whole
        } else {
          const prefix2 = sheet2CellRaw === undefined ? "" : `${sheet2CellRaw}!`
          const cols = shiftAxisRange(Math.min(col1, col2), Math.max(col1, col2), colFrom, colDelta)
          const rows = shiftAxisRange(Math.min(row1, row2), Math.max(row1, row2), rowFrom, rowDelta)
          if (cols === undefined || rows === undefined || cols[0] > maxExcelColumn || rows[0] > maxExcelRow) {
            out += "#REF!"
          } else {
            const clampedColEnd = Math.min(cols[1], maxExcelColumn)
            const clampedRowEnd = Math.min(rows[1], maxExcelRow)
            const [nc1, nc2] = col1 <= col2 ? [cols[0], clampedColEnd] : [clampedColEnd, cols[0]]
            const [nr1, nr2] = row1 <= row2 ? [rows[0], clampedRowEnd] : [clampedRowEnd, rows[0]]
            out += `${prefix1}${col1Abs}${columnName(nc1)}${row1Abs}${nr1}${cellSep ?? ":"}${prefix2}${col2Abs}${
              columnName(nc2)
            }${row2Abs}${nr2}`
          }
        }
      } else if (!matches1) {
        out += whole
      } else {
        out += shiftSingleCell(prefix1, col1Abs!, col1, row1Abs!, row1, rowFrom, rowDelta, colFrom, colDelta, whole)
      }
    }
    last = m.index + whole.length
  }
  return out + Str.slice(last)(input)
}

const shiftFormulaRefs = (
  formulaText: string,
  targetSheet: string,
  sameSheet: boolean,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number
): string =>
  mapFormulaNonStrings(
    formulaText,
    (seg, prevChar) => shiftFormulaSegment(seg, prevChar, targetSheet, sameSheet, rowFrom, rowDelta, colFrom, colDelta),
    true
  )

const shiftAxisRange = (
  start: number,
  end: number,
  from: number,
  delta: number
): readonly [number, number] | undefined => {
  if (delta === 0) return [start, end]
  if (delta > 0) {
    return [start >= from ? start + delta : start, end >= from ? end + delta : end]
  }
  const delEnd = from - delta // exclusive
  if (start >= from && end < delEnd) return undefined
  const nextStart = start >= delEnd ? start + delta : start >= from ? from : start
  const nextEnd = end >= delEnd ? end + delta : end >= from ? from - 1 : end
  return Num.between(nextStart, { minimum: 1, maximum: nextEnd }) ? [nextStart, nextEnd] : undefined
}

const shiftBoundedAxisRange = (
  start: number,
  end: number,
  from: number,
  delta: number,
  maxBound: number
): readonly [number, number] | undefined => {
  const shifted = shiftAxisRange(start, end, from, delta)
  if (shifted === undefined || shifted[0] > maxBound) return undefined
  return [shifted[0], Math.min(shifted[1], maxBound)]
}

const shiftRange = (
  range: string,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number
): string | undefined => {
  const parts = Str.split(":")(range)
  if (parts.length === 1) {
    if (!/^[A-Z]{1,3}[1-9]\d*$/i.test(parts[0]!)) return range
    const a = parseAddress(parts[0]!)
    const cols = shiftBoundedAxisRange(a.column, a.column, colFrom, colDelta, maxExcelColumn)
    const rows = shiftBoundedAxisRange(a.row, a.row, rowFrom, rowDelta, maxExcelRow)
    if (cols === undefined || rows === undefined) return undefined
    return formatAddress(cols[0], rows[0])
  }
  if (parts.length !== 2) return range
  const a = parseAddress(parts[0]!)
  const b = parseAddress(parts[1]!)
  const cols = shiftBoundedAxisRange(
    Math.min(a.column, b.column),
    Math.max(a.column, b.column),
    colFrom,
    colDelta,
    maxExcelColumn
  )
  const rows = shiftBoundedAxisRange(
    Math.min(a.row, b.row),
    Math.max(a.row, b.row),
    rowFrom,
    rowDelta,
    maxExcelRow
  )
  if (cols === undefined || rows === undefined) return undefined
  return `${formatAddress(cols[0], rows[0])}:${formatAddress(cols[1], rows[1])}`
}

const shiftSqref = (
  sqref: string,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number
): string | undefined => {
  const shifted = Arr.flatMap(Str.split(/\s+/)(Str.trim(sqref)), (tok) => {
    if (tok.length === 0) return []
    const next = shiftRange(tok, rowFrom, rowDelta, colFrom, colDelta)
    return next === undefined ? [] : [next]
  })
  return shifted.length === 0 ? undefined : Arr.join(shifted, " ")
}

const rangeColBounds = (range: string): readonly [number, number] | undefined => {
  const parts = Str.split(":")(Str.trim(range))
  if (parts.length !== 1 && parts.length !== 2) return undefined
  const a = parseAddress(parts[0]!)
  const b = parts.length === 2 ? parseAddress(parts[1]!) : a
  return [Math.min(a.column, b.column), Math.max(a.column, b.column)]
}

const rewriteTableColumnsFormulas = (
  tcEl: Xml.Element,
  rewriteFormula: (text: string) => string
): readonly [Xml.Element, boolean] => {
  let changed = false
  const mappedCols = Arr.map(elements(tcEl), (colEl) => {
    if (colEl.name !== "tableColumn") return colEl
    let colChanged = false
    const mappedChildren = Arr.map(colEl.children, (ch) => {
      if (typeof ch === "string" || (ch.name !== "calculatedColumnFormula" && ch.name !== "totalsRowFormula")) {
        return ch
      }
      const orig = ownText(ch)
      const updated = rewriteFormula(orig)
      if (updated === orig) return ch
      colChanged = true
      changed = true
      return withChildren(ch, [updated])
    })
    return colChanged ? withChildren(colEl, mappedChildren) : colEl
  })
  return changed ? [withChildren(tcEl, mappedCols), true] : [tcEl, false]
}

const shiftSortStateElement = (
  ss: Xml.Element,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number
): Xml.Element | undefined => {
  const shiftedSortRef = ss.attributes.ref === undefined
    ? undefined
    : shiftRange(ss.attributes.ref, rowFrom, rowDelta, colFrom, colDelta)
  if (ss.attributes.ref !== undefined && shiftedSortRef === undefined) return undefined
  const hadConds = childrenNamed(ss, "sortCondition").length > 0
  const mappedSortChildren = Arr.flatMap(elements(ss), (sc): ReadonlyArray<Xml.Element> => {
    if (sc.name !== "sortCondition" || sc.attributes.ref === undefined) return [sc]
    const shiftedCondRef = shiftRange(sc.attributes.ref, rowFrom, rowDelta, colFrom, colDelta)
    return shiftedCondRef === undefined ? [] : [withAttributes(sc, { ref: shiftedCondRef })]
  })
  if (hadConds && !Arr.some(mappedSortChildren, (sc) => sc.name === "sortCondition")) return undefined
  const nextSortEl = shiftedSortRef === undefined ? ss : withAttributes(ss, { ref: shiftedSortRef })
  return withChildren(nextSortEl, mappedSortChildren)
}

const shiftAutoFilterElement = (
  af: Xml.Element,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number
): Xml.Element | undefined => {
  const oldRef = af.attributes.ref
  if (oldRef === undefined) return af
  const nextRef = shiftRange(oldRef, rowFrom, rowDelta, colFrom, colDelta)
  if (nextRef === undefined) return undefined
  const oldBounds = rangeColBounds(oldRef)
  const nextBounds = rangeColBounds(nextRef)
  const nextChildren = Arr.flatMap(elements(af), (ch): ReadonlyArray<Xml.Element> => {
    if (
      ch.name === "filterColumn" && ch.attributes.colId !== undefined && oldBounds !== undefined &&
      nextBounds !== undefined
    ) {
      const oldColId = Number(ch.attributes.colId)
      if (!Number.isInteger(oldColId) || oldColId < 0) return [ch]
      const absCol = oldBounds[0] + oldColId
      if (colDelta < 0 && absCol >= colFrom && absCol < colFrom - colDelta) return []
      const nextAbsCol = colDelta !== 0 && absCol >= colFrom ? absCol + colDelta : absCol
      if (!Num.between(nextAbsCol, { minimum: nextBounds[0], maximum: nextBounds[1] })) return []
      return [withAttributes(ch, { colId: String(nextAbsCol - nextBounds[0]) })]
    }
    if (ch.name === "sortState") {
      const shiftedSs = shiftSortStateElement(ch, rowFrom, rowDelta, colFrom, colDelta)
      return shiftedSs === undefined ? [] : [shiftedSs]
    }
    return [ch]
  })
  return withChildren(withAttributes(af, { ref: nextRef }), nextChildren)
}

const shiftSheetGrid = (
  self: Workbook,
  sheet: string,
  rowFrom: number,
  rowDelta: number,
  colFrom: number,
  colDelta: number
): Workbook => {
  const { path, xml } = getSheet(self, sheet)
  const editedRows = rowsOf(xml)
  const sharedMasters = collectSharedMasters(xml)
  let editedFormulaCount = 0
  if (sharedMasters.size > 0) {
    for (const r of editedRows) {
      for (const c of cellsOf(r.element)) {
        if (child(c.element, "f") !== undefined) editedFormulaCount++
      }
    }
  }
  const formulaBudget = makeFormulaExpansionBudget(editedFormulaCount)
  const nextRows: Array<Xml.Element> = []
  let touchedFormula = false
  for (const r of editedRows) {
    const rowDeleted = rowDelta < 0 && r.index >= rowFrom && r.index < rowFrom - rowDelta
    const newRow = rowDelta !== 0 && r.index >= rowFrom ? r.index + rowDelta : r.index
    if (rowDeleted || newRow > maxExcelRow) {
      if (!touchedFormula && Arr.some(cellsOf(r.element), (c) => child(c.element, "f") !== undefined)) {
        touchedFormula = true
      }
      continue
    }
    const nextCells: Array<Xml.Element> = []
    for (const c of cellsOf(r.element)) {
      const colDeleted = colDelta < 0 && c.index >= colFrom && c.index < colFrom - colDelta
      const newCol = colDelta !== 0 && c.index >= colFrom ? c.index + colDelta : c.index
      if (colDeleted || newCol > maxExcelColumn) {
        if (!touchedFormula && child(c.element, "f") !== undefined) {
          touchedFormula = true
        }
        continue
      }
      const newAddr = formatAddress(newCol, newRow)
      let cellEl = withAttributes(c.element, { r: newAddr })
      const f = child(cellEl, "f")
      if (f !== undefined) {
        touchedFormula = true
        const isShared = f.attributes.t === "shared"
        const rawFormula = isShared
          ? resolveCellFormula(sharedMasters, f, r.index, c.index, formulaBudget)
          : ownText(f)
        const shifted = shiftFormulaRefs(rawFormula, sheet, true, rowFrom, rowDelta, colFrom, colDelta)
        let nextF: Xml.Element
        if (isShared) {
          nextF = rawFormula.length > 0 ? standaloneFormulaElement(f, shifted) : f
        } else {
          const nextFRef = f.attributes.ref === undefined
            ? undefined
            : shiftRange(f.attributes.ref, rowFrom, rowDelta, colFrom, colDelta)
          nextF = f.attributes.ref === undefined
            ? withChildren(f, [shifted])
            : nextFRef === undefined
            ? el("f", Record.filter(f.attributes, (_v, k) => k !== "ref"), [shifted])
            : withChildren(withAttributes(f, { ref: nextFRef }), [shifted])
        }
        cellEl = updateChild(cellEl, "f", ["v"], () => nextF)
        if (shifted !== rawFormula) {
          cellEl = clearCellCachedValue(cellEl)
        }
      }
      nextCells.push(cellEl)
    }
    const { spans: _, ...attrs } = r.element.attributes
    nextRows.push(el("row", { ...attrs, r: String(newRow) }, nextCells))
  }
  let next = updateChild(xml, "sheetData", [], (d) => withChildren(d ?? el("sheetData"), nextRows))
  if (colDelta !== 0) {
    const shiftedSheetChildren = Arr.flatMap(next.children, (node): ReadonlyArray<string | Xml.Element> => {
      if (typeof node === "string" || node.name !== "cols") return [node]
      const shiftedCols = shiftColsElement(node, colFrom, colDelta)
      return shiftedCols === undefined ? [] : [shiftedCols]
    })
    next = withChildren(next, shiftedSheetChildren)
  }
  next = updateChild(
    next,
    "dimension",
    ["sheetViews", "sheetFormatPr", "cols", "sheetData"],
    () => el("dimension", { ref: usedRange(nextRows) })
  )
  const mc = child(next, "mergeCells")
  if (mc !== undefined) {
    const shiftedMerges = Arr.flatMap(childrenNamed(mc, "mergeCell"), (m) => {
      const s = shiftRange(m.attributes.ref ?? "", rowFrom, rowDelta, colFrom, colDelta)
      return s === undefined ? [] : [el("mergeCell", { ref: s })]
    })
    next = shiftedMerges.length === 0
      ? withChildren(next, Arr.filter(elements(next), (n) => n.name !== "mergeCells"))
      : insertSheetChild(next, list("mergeCells", ...shiftedMerges))
  }
  const af = child(next, "autoFilter")
  if (af?.attributes.ref !== undefined) {
    const shiftedAf = shiftAutoFilterElement(af, rowFrom, rowDelta, colFrom, colDelta)
    next = shiftedAf === undefined
      ? withChildren(next, Arr.filter(elements(next), (n) => n.name !== "autoFilter"))
      : insertSheetChild(next, shiftedAf)
  }
  const sheetSort = child(next, "sortState")
  if (sheetSort !== undefined) {
    const shiftedSort = shiftSortStateElement(sheetSort, rowFrom, rowDelta, colFrom, colDelta)
    next = shiftedSort === undefined
      ? withChildren(next, Arr.filter(elements(next), (n) => n.name !== "sortState"))
      : insertSheetChild(next, shiftedSort)
  }
  const hl = child(next, "hyperlinks")
  const droppedHyperlinkRelIds: Array<string> = []
  if (hl !== undefined) {
    const shiftedLinks = Arr.flatMap(childrenNamed(hl, "hyperlink"), (h) => {
      const s = shiftRange(h.attributes.ref ?? "", rowFrom, rowDelta, colFrom, colDelta)
      if (s === undefined) {
        const rid = relationshipId(h)
        if (rid !== undefined) droppedHyperlinkRelIds.push(rid)
        return []
      }
      const nextLocation = h.attributes["r:id"] === undefined && h.attributes.location !== undefined
        ? shiftFormulaRefs(h.attributes.location, sheet, true, rowFrom, rowDelta, colFrom, colDelta)
        : undefined
      return [
        withAttributes(h, {
          ref: s,
          ...(nextLocation === undefined ? {} : { location: nextLocation })
        })
      ]
    })
    next = shiftedLinks.length === 0
      ? withChildren(next, Arr.filter(elements(next), (n) => n.name !== "hyperlinks"))
      : insertSheetChild(next, withChildren(hl, shiftedLinks))
  }
  const dvs = child(next, "dataValidations")
  if (dvs !== undefined) {
    const shiftedDvs = Arr.flatMap(childrenNamed(dvs, "dataValidation"), (dv) => {
      const s = shiftSqref(dv.attributes.sqref ?? "", rowFrom, rowDelta, colFrom, colDelta)
      if (s === undefined) return []
      const mappedChildren = Arr.map(elements(dv), (ch) =>
        ch.name === "formula1" || ch.name === "formula2"
          ? withChildren(ch, [shiftFormulaRefs(ownText(ch), sheet, true, rowFrom, rowDelta, colFrom, colDelta)])
          : ch)
      return [withChildren(withAttributes(dv, { sqref: s }), mappedChildren)]
    })
    next = shiftedDvs.length === 0
      ? withChildren(next, Arr.filter(elements(next), (n) => n.name !== "dataValidations"))
      : insertSheetChild(next, withChildren(withAttributes(dvs, { count: String(shiftedDvs.length) }), shiftedDvs))
  }
  const cfs = childrenNamed(next, "conditionalFormatting")
  if (cfs.length > 0) {
    const mapped = Arr.flatMap(elements(next), (n) => {
      if (n.name !== "conditionalFormatting") return [n]
      const s = shiftSqref(n.attributes.sqref ?? "", rowFrom, rowDelta, colFrom, colDelta)
      if (s === undefined) return []
      const rules = Arr.map(elements(n), (rule) => {
        if (rule.name !== "cfRule") return rule
        return rewriteCfRule(
          rule,
          (orig) => shiftFormulaRefs(orig, sheet, true, rowFrom, rowDelta, colFrom, colDelta)
        )[0]
      })
      return [withChildren(withAttributes(n, { sqref: s }), rules)]
    })
    next = withChildren(next, mapped)
  }
  const sheetExt = child(next, "extLst")
  if (sheetExt !== undefined) {
    const [nextExt, extChanged] = rewriteExtLstElement(
      sheetExt,
      (t) => shiftFormulaRefs(t, sheet, true, rowFrom, rowDelta, colFrom, colDelta),
      (sq) => shiftSqref(sq, rowFrom, rowDelta, colFrom, colDelta)
    )
    if (extChanged) {
      next = nextExt === undefined
        ? withChildren(next, Arr.filter(elements(next), (n) => n.name !== "extLst"))
        : updateChild(next, "extLst", [], () => nextExt)
    }
  }

  let pkg = pruneOrphanExternalRels(Opc.setXml(self.package, path, next), path, next, droppedHyperlinkRelIds)

  // Shift cell refs in attached worksheet comments part if present
  const commentsPath = Opc.related(pkg, path, "comments")[0]
  const commentsXml = commentsPath === undefined ? undefined : Opc.getXml(pkg, commentsPath)
  if (commentsPath !== undefined && commentsXml !== undefined) {
    const cl = child(commentsXml, "commentList")
    if (cl !== undefined) {
      const shiftedComments = Arr.flatMap(childrenNamed(cl, "comment"), (cm) => {
        const s = shiftRange(cm.attributes.ref ?? "", rowFrom, rowDelta, colFrom, colDelta)
        return s === undefined ? [] : [withAttributes(cm, { ref: s })]
      })
      pkg = Opc.setXml(
        pkg,
        commentsPath,
        updateChild(commentsXml, "commentList", [], () => withChildren(cl, shiftedComments))
      )
    }
  }

  // Shift or prune worksheet table parts (xl/tables/*.xml) attached to this sheet
  const removedTableRelIds = new Set<string>()
  const headerCellsToWrite: Array<{ readonly address: string; readonly value: string }> = []
  for (const rel of Opc.relationships(pkg, path)) {
    if (rel.type !== "table") continue
    const tablePath = rel.path
    const tableXml = Opc.getXml(pkg, tablePath)
    if (tableXml === undefined || tableXml.attributes.ref === undefined) continue
    const refParts = Str.split(":")(tableXml.attributes.ref)
    if (refParts.length !== 1 && refParts.length !== 2) continue
    const a = parseAddress(refParts[0]!)
    const b = refParts.length === 2 ? parseAddress(refParts[1]!) : a
    const oldC1 = Math.min(a.column, b.column)
    const oldC2 = Math.max(a.column, b.column)
    const oldR1 = Math.min(a.row, b.row)
    const oldR2 = Math.max(a.row, b.row)
    const nextCols = shiftBoundedAxisRange(oldC1, oldC2, colFrom, colDelta, maxExcelColumn)
    const nextRows = shiftBoundedAxisRange(oldR1, oldR2, rowFrom, rowDelta, maxExcelRow)
    const hasHeader = tableXml.attributes.headerRowCount !== "0"
    const rawTotalsCount = Number(tableXml.attributes.totalsRowCount ?? "0")
    const totalsCount = Number.isInteger(rawTotalsCount) && rawTotalsCount > 0 ? rawTotalsCount : 0
    const hasTotals = totalsCount > 0
    const headerDeleted = hasHeader && rowDelta < 0 && oldR1 >= rowFrom && oldR1 < rowFrom - rowDelta
    const totalsDeleted = hasTotals && (
      (rowDelta < 0 && oldR2 >= rowFrom && oldR2 < rowFrom - rowDelta) ||
      (rowDelta > 0 && oldR2 >= rowFrom && oldR2 + rowDelta > maxExcelRow)
    )
    const oldDataStart = oldR1 + (hasHeader ? 1 : 0)
    const oldDataEnd = oldR2 - totalsCount
    const survivingDataRows = oldDataEnd >= oldDataStart
      ? shiftBoundedAxisRange(oldDataStart, oldDataEnd, rowFrom, rowDelta, maxExcelRow)
      : undefined
    const noDataRowLeft = oldDataEnd >= oldDataStart && survivingDataRows === undefined
    if (nextCols === undefined || nextRows === undefined || headerDeleted || noDataRowLeft) {
      pkg = Opc.unlink(pkg, path, [tablePath])
      removedTableRelIds.add(rel.id)
      continue
    }
    const nextTableRef = refParts.length === 1 && nextCols[0] === nextCols[1] && nextRows[0] === nextRows[1]
      ? formatAddress(nextCols[0], nextRows[0])
      : `${formatAddress(nextCols[0], nextRows[0])}:${formatAddress(nextCols[1], nextRows[1])}`
    const baseTableAttrs = totalsDeleted
      ? Record.filter(tableXml.attributes, (_v, k) => k !== "totalsRowCount" && k !== "totalsRowShown")
      : tableXml.attributes
    let nextTable = el(tableXml.name, { ...baseTableAttrs, ref: nextTableRef }, tableXml.children)
    const tAf = child(nextTable, "autoFilter")
    if (tAf?.attributes.ref !== undefined) {
      let shiftedTAf = shiftAutoFilterElement(tAf, rowFrom, rowDelta, colFrom, colDelta)
      if (shiftedTAf?.attributes.ref !== undefined) {
        // Reconcile table autoFilter end row with the table's updated data boundary
        // (e.g. inserting a row immediately above a totals row expands data rows)
        const oldAfParts = Str.split(":")(Str.trim(tAf.attributes.ref))
        const oldAfEndRow = oldAfParts.length === 2
          ? Math.max(parseAddress(oldAfParts[0]!).row, parseAddress(oldAfParts[1]!).row)
          : oldAfParts.length === 1
          ? parseAddress(oldAfParts[0]!).row
          : undefined
        const nextDataEnd = nextRows[1] - (totalsDeleted ? 0 : totalsCount)
        if (oldAfEndRow === oldDataEnd && nextDataEnd >= nextRows[0]) {
          const nextAfParts = Str.split(":")(Str.trim(shiftedTAf.attributes.ref))
          if (nextAfParts.length === 1 || nextAfParts.length === 2) {
            const na = parseAddress(nextAfParts[0]!)
            const nb = nextAfParts.length === 2 ? parseAddress(nextAfParts[1]!) : na
            const afC1 = Math.min(na.column, nb.column)
            const afC2 = Math.max(na.column, nb.column)
            const afR1 = Math.min(na.row, nb.row)
            if (nextDataEnd >= afR1) {
              const reconciledRef = afC1 === afC2 && afR1 === nextDataEnd && nextAfParts.length === 1
                ? formatAddress(afC1, afR1)
                : `${formatAddress(afC1, afR1)}:${formatAddress(afC2, nextDataEnd)}`
              shiftedTAf = withAttributes(shiftedTAf, { ref: reconciledRef })
            }
          }
        }
      }
      nextTable = shiftedTAf === undefined
        ? withChildren(nextTable, Arr.filter(elements(nextTable), (n) => n.name !== "autoFilter"))
        : updateChild(nextTable, "autoFilter", [], () => shiftedTAf!)
    }
    const tSort = child(nextTable, "sortState")
    if (tSort !== undefined) {
      const shiftedTSort = shiftSortStateElement(tSort, rowFrom, rowDelta, colFrom, colDelta)
      nextTable = shiftedTSort === undefined
        ? withChildren(nextTable, Arr.filter(elements(nextTable), (n) => n.name !== "sortState"))
        : updateChild(nextTable, "sortState", [], () => shiftedTSort)
    }
    // Reconcile <tableColumns> when columns are inserted inside or deleted across the table,
    // clear totals-row metadata if the totals row was deleted, and shift column formulas
    const tcEl = child(nextTable, "tableColumns")
    if (tcEl !== undefined) {
      let currentTc = tcEl
      if (colDelta !== 0) {
        const oldCols = childrenNamed(tcEl, "tableColumn")
        let updatedCols: ReadonlyArray<Xml.Element> = oldCols
        if (colDelta > 0 && colFrom > oldC1 && colFrom <= oldC2) {
          let maxId = 0
          const usedNames = new Set<string>()
          for (const colEl of oldCols) {
            const id = Number(colEl.attributes.id ?? "0")
            if (Number.isInteger(id) && id > maxId) maxId = id
            if (colEl.attributes.name !== undefined) usedNames.add(Str.toLowerCase(colEl.attributes.name))
          }
          const inserted: Array<Xml.Element> = []
          let nameNum = oldCols.length + 1
          const insertedCount = Num.clamp(colDelta, { minimum: 0, maximum: Math.max(0, nextCols[1] - colFrom + 1) })
          for (let k = 0; k < insertedCount; k++) {
            let colName = `Column${nameNum++}`
            while (usedNames.has(Str.toLowerCase(colName))) colName = `Column${nameNum++}`
            usedNames.add(Str.toLowerCase(colName))
            inserted.push(el("tableColumn", { id: String(++maxId), name: colName }))
            if (hasHeader && colFrom + k <= nextCols[1]) {
              headerCellsToWrite.push({ address: formatAddress(colFrom + k, nextRows[0]), value: colName })
            }
          }
          const insertIdx = colFrom - oldC1
          updatedCols = [...Arr.take(oldCols, insertIdx), ...inserted, ...Arr.drop(oldCols, insertIdx)]
        } else if (colDelta < 0) {
          const delEnd = colFrom - colDelta
          updatedCols = Arr.filter(oldCols, (_colEl, idx) => {
            const origCol = oldC1 + idx
            return !(origCol >= colFrom && origCol < delEnd)
          })
        }
        const expectedWidth = nextCols[1] - nextCols[0] + 1
        if (updatedCols.length > expectedWidth) {
          updatedCols = Arr.take(updatedCols, expectedWidth)
        }
        if (updatedCols !== oldCols) {
          currentTc = list("tableColumns", ...updatedCols)
        }
      }
      if (totalsDeleted) {
        currentTc = withChildren(
          currentTc,
          Arr.map(elements(currentTc), (colEl) => {
            if (colEl.name !== "tableColumn") return colEl
            const cleanedAttrs = Record.filter(
              colEl.attributes,
              (_v, k) => k !== "totalsRowFunction" && k !== "totalsRowLabel" && k !== "totalsRowDxfId"
            )
            const cleanedChildren = Arr.filter(
              colEl.children,
              (ch) => typeof ch === "string" || ch.name !== "totalsRowFormula"
            )
            return el(colEl.name, cleanedAttrs, cleanedChildren)
          })
        )
      }
      const [formulaShiftedTc, formulaChanged] = rewriteTableColumnsFormulas(
        currentTc,
        (t) => shiftFormulaRefs(t, sheet, true, rowFrom, rowDelta, colFrom, colDelta)
      )
      if (currentTc !== tcEl || formulaChanged) {
        nextTable = updateChild(nextTable, "tableColumns", [], () => formulaShiftedTc)
      }
    }
    pkg = Opc.setXml(pkg, tablePath, nextTable)
  }
  if (headerCellsToWrite.length > 0) {
    const headerPatch: Record<string, string> = {}
    for (const hCell of headerCellsToWrite) headerPatch[hCell.address] = hCell.value
    pkg = setCells(make(pkg, self.main), sheet, headerPatch).package
  }
  if (removedTableRelIds.size > 0) {
    const currentSheet = Opc.getXml(pkg, path)
    if (currentSheet !== undefined) {
      const tp = child(currentSheet, "tableParts")
      if (tp !== undefined) {
        const keptParts = Arr.filter(
          childrenNamed(tp, "tablePart"),
          (p) => !removedTableRelIds.has(p.attributes["r:id"] ?? "")
        )
        const updatedSheet = keptParts.length === 0
          ? withChildren(currentSheet, Arr.filter(elements(currentSheet), (n) => n.name !== "tableParts"))
          : insertSheetChild(currentSheet, list("tableParts", ...keptParts))
        pkg = Opc.setXml(pkg, path, updatedSheet)
      }
    }
  }

  // Shift workbook definedNames referencing `sheet`
  const allSheetNames = sheetNames(self)
  const editedIdx = Option.getOrElse(Arr.findFirstIndex(allSheetNames, isNamed(sheet)), () => -1)
  const mainXml = root(make(pkg, self.main))
  const dn = child(mainXml, "definedNames")
  if (dn !== undefined) {
    let dnChanged = false
    const shiftedDn = Arr.map(elements(dn), (entry) => {
      if (entry.name !== "definedName") return entry
      const orig = ownText(entry)
      const localId = entry.attributes.localSheetId
      const isLocalToSheet = localId !== undefined && Number(localId) === editedIdx
      const shifted = shiftFormulaRefs(orig, sheet, isLocalToSheet, rowFrom, rowDelta, colFrom, colDelta)
      if (shifted === orig) return entry
      dnChanged = true
      return withChildren(entry, [shifted])
    })
    if (dnChanged) {
      pkg = Opc.setXml(pkg, self.main, updateChild(mainXml, "definedNames", [], () => withChildren(dn, shiftedDn)))
    }
  }

  // Shift cross-sheet formula references on all other sheets (cells, data validations, conditional formatting) targeting `sheet`
  const sheetQualRe = /"(?:[^"]|"")*"|(?:('(?:[^']|'')+')|([\p{L}_][\p{L}\p{N}_.]*))!/gu
  const mayReferenceSheet = (formula: string): boolean => {
    if (!Str.includes("!")(formula)) return false
    sheetQualRe.lastIndex = 0
    for (let m = sheetQualRe.exec(formula); m !== null; m = sheetQualRe.exec(formula)) {
      if (m[1] === undefined && m[2] === undefined) continue
      const raw = m[1] !== undefined
        ? Str.replaceAll("''", "'")(Str.slice(1, -1)(m[1]))
        : m[2]!
      if (isNamed(sheet)(raw)) return true
    }
    return false
  }
  for (const otherName of allSheetNames) {
    if (isNamed(sheet)(otherName)) continue
    const other = getSheet(self, otherName)
    let otherXml = other.xml
    let otherChanged = false
    let otherRowsChanged = false
    const otherRawRows = rowsOf(otherXml)
    const otherMasters = collectSharedMasters(otherXml)
    const candidateSharedGroups = new Set<string>()
    for (const [siKey, master] of otherMasters.entries()) {
      if (mayReferenceSheet(master.formula)) candidateSharedGroups.add(siKey)
    }
    const affectedSharedGroups = new Set<string>()
    const shiftedSharedCells = new Map<string, { readonly resolved: string; readonly shifted: string }>()
    if (candidateSharedGroups.size > 0) {
      let candidateCellCount = 0
      for (const r of otherRawRows) {
        for (const c of cellsOf(r.element)) {
          const f = child(c.element, "f")
          if (
            f !== undefined && f.attributes.t === "shared" && f.attributes.si !== undefined &&
            candidateSharedGroups.has(normalizeSharedIndex(f.attributes.si))
          ) {
            candidateCellCount++
          }
        }
      }
      const otherFormulaBudget = makeFormulaExpansionBudget(candidateCellCount)
      for (const r of otherRawRows) {
        for (const c of cellsOf(r.element)) {
          const f = child(c.element, "f")
          if (f === undefined || f.attributes.t !== "shared" || f.attributes.si === undefined) continue
          const siKey = normalizeSharedIndex(f.attributes.si)
          if (!candidateSharedGroups.has(siKey)) continue
          const resolved = resolveCellFormula(otherMasters, f, r.index, c.index, otherFormulaBudget)
          const shifted = shiftFormulaRefs(resolved, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
          shiftedSharedCells.set(`${r.index},${c.index}`, { resolved, shifted })
          if (shifted !== resolved) affectedSharedGroups.add(siKey)
        }
      }
    }
    const otherRows = Arr.map(otherRawRows, (r) => {
      let rowChanged = false
      const otherCells = Arr.map(cellsOf(r.element), (c) => {
        const f = child(c.element, "f")
        if (f === undefined) return c.element
        if (
          f.attributes.t === "shared" &&
          f.attributes.si !== undefined &&
          affectedSharedGroups.has(normalizeSharedIndex(f.attributes.si))
        ) {
          const cached = shiftedSharedCells.get(`${r.index},${c.index}`)
          const resolved = cached !== undefined
            ? cached.resolved
            : resolveCellFormula(otherMasters, f, r.index, c.index)
          const shifted = cached !== undefined
            ? cached.shifted
            : shiftFormulaRefs(resolved, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
          rowChanged = true
          otherRowsChanged = true
          otherChanged = true
          touchedFormula = true
          const withFormula = updateChild(c.element, "f", ["v"], () => standaloneFormulaElement(f, shifted))
          return shifted !== resolved
            ? clearCellCachedValue(withFormula)
            : withFormula
        }
        const orig = ownText(f)
        if (!mayReferenceSheet(orig)) return c.element
        const shifted = shiftFormulaRefs(orig, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
        if (shifted === orig) return c.element
        rowChanged = true
        otherRowsChanged = true
        otherChanged = true
        touchedFormula = true
        const withFormula = updateChild(c.element, "f", ["v"], () => withChildren(f, [shifted]))
        return clearCellCachedValue(withFormula)
      })
      return rowChanged ? withChildren(r.element, otherCells) : r.element
    })
    if (otherRowsChanged) {
      otherXml = updateChild(otherXml, "sheetData", [], (d) => withChildren(d ?? el("sheetData"), otherRows))
    }
    const otherDvs = child(otherXml, "dataValidations")
    if (otherDvs !== undefined) {
      let dvChanged = false
      const mappedDvs = Arr.map(childrenNamed(otherDvs, "dataValidation"), (dv) => {
        const mappedChildren = Arr.map(elements(dv), (ch) => {
          if (ch.name !== "formula1" && ch.name !== "formula2") return ch
          const orig = ownText(ch)
          const shifted = shiftFormulaRefs(orig, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
          if (shifted === orig) return ch
          dvChanged = true
          return withChildren(ch, [shifted])
        })
        return withChildren(dv, mappedChildren)
      })
      if (dvChanged) {
        otherChanged = true
        otherXml = insertSheetChild(
          otherXml,
          withChildren(withAttributes(otherDvs, { count: String(mappedDvs.length) }), mappedDvs)
        )
      }
    }
    if (childrenNamed(otherXml, "conditionalFormatting").length > 0) {
      let cfChanged = false
      const mappedEls = Arr.map(elements(otherXml), (n) => {
        if (n.name !== "conditionalFormatting") return n
        const rules = Arr.map(elements(n), (rule) => {
          if (rule.name !== "cfRule") return rule
          const [nextRule, ruleChanged] = rewriteCfRule(
            rule,
            (orig) => shiftFormulaRefs(orig, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
          )
          if (ruleChanged) cfChanged = true
          return nextRule
        })
        return withChildren(n, rules)
      })
      if (cfChanged) {
        otherChanged = true
        otherXml = withChildren(otherXml, mappedEls)
      }
    }
    const otherExt = child(otherXml, "extLst")
    if (otherExt !== undefined) {
      const [nextExt, extChanged] = rewriteExtLstElement(
        otherExt,
        (t) => shiftFormulaRefs(t, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
      )
      if (extChanged) {
        otherChanged = true
        otherXml = nextExt === undefined
          ? withChildren(otherXml, Arr.filter(elements(otherXml), (n) => n.name !== "extLst"))
          : updateChild(otherXml, "extLst", [], () => nextExt)
      }
    }
    const otherHl = child(otherXml, "hyperlinks")
    if (otherHl !== undefined) {
      let hlChanged = false
      const mappedLinks = Arr.map(elements(otherHl), (h) => {
        if (h.name !== "hyperlink" || h.attributes["r:id"] !== undefined || h.attributes.location === undefined) {
          return h
        }
        const shiftedLoc = shiftFormulaRefs(h.attributes.location, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
        if (shiftedLoc === h.attributes.location) return h
        hlChanged = true
        return withAttributes(h, { location: shiftedLoc })
      })
      if (hlChanged) {
        otherChanged = true
        otherXml = insertSheetChild(otherXml, withChildren(otherHl, mappedLinks))
      }
    }
    if (otherChanged) {
      pkg = Opc.setXml(pkg, other.path, otherXml)
    }
    for (const rel of Opc.relationships(pkg, other.path)) {
      if (rel.type !== "table") continue
      const tableXml = Opc.getXml(pkg, rel.path)
      const tcEl = tableXml === undefined ? undefined : child(tableXml, "tableColumns")
      if (tableXml === undefined || tcEl === undefined) continue
      const [nextTc, tcChanged] = rewriteTableColumnsFormulas(
        tcEl,
        (t) => shiftFormulaRefs(t, sheet, false, rowFrom, rowDelta, colFrom, colDelta)
      )
      if (tcChanged) {
        pkg = Opc.setXml(pkg, rel.path, updateChild(tableXml, "tableColumns", [], () => nextTc))
      }
    }
  }

  return recalculate(make(pkg, self.main), touchedFormula)
}

const validateGridEdit = (at: number, count: number, maxAxis: number, label: string): void => {
  if (!Number.isFinite(at) || !Number.isInteger(at) || !Num.between(at, { minimum: 1, maximum: maxAxis })) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `${label} index must be an integer between 1 and ${maxAxis}, got ${at}` })
    })
  }
  if (!Number.isFinite(count) || !Number.isInteger(count)) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `${label} count must be a finite integer, got ${count}` })
    })
  }
}

/**
 * Inserts `count` blank rows at 1-based row `atRow`, shifting existing rows,
 * formula references (including `$`-anchored, whole-row/column, cross-sheet,
 * and shared-formula groups), `<f ref>`, merge ranges, auto-filters,
 * hyperlinks, comments, validations and conditional formatting (including
 * `<extLst>` `x14:` rules), workbook defined names, and attached worksheet
 * tables down. Rows or cells pushed past row 1,048,576 are dropped. Note that
 * drawing anchors and 3-D sheet range refs are not rewritten.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const insertRows: {
  (sheet: string, atRow: number, count?: number): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, atRow: number, count?: number): Workbook
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Workbook, sheet: string, atRow: number, count = 1): Workbook => {
    validateGridEdit(atRow, count, maxExcelRow, "Row")
    return count <= 0 ? self : shiftSheetGrid(self, sheet, atRow, count, 1, 0)
  }
)

/**
 * Deletes `count` rows starting at 1-based row `atRow`, shifting lower rows,
 * formula references, merge ranges, auto-filters, hyperlinks, comments,
 * validations, and conditional formatting up.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const deleteRows: {
  (sheet: string, atRow: number, count?: number): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, atRow: number, count?: number): Workbook
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Workbook, sheet: string, atRow: number, count = 1): Workbook => {
    validateGridEdit(atRow, count, maxExcelRow, "Row")
    return count <= 0 ? self : shiftSheetGrid(self, sheet, atRow, -count, 1, 0)
  }
)

/**
 * Inserts `count` blank columns at `atColumn` (1-based index or column letter like `"B"`),
 * shifting existing columns, `<cols>` widths/visibility, formula references
 * (including shared formulas), merges, auto-filters, hyperlinks, comments,
 * validations, and conditional formatting right.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const insertColumns: {
  (sheet: string, atColumn: number | string, count?: number): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, atColumn: number | string, count?: number): Workbook
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Workbook, sheet: string, atColumn: number | string, count = 1): Workbook => {
    const col = typeof atColumn === "string" ? parseColumn(atColumn) : atColumn
    validateGridEdit(col, count, maxExcelColumn, "Column")
    return count <= 0 ? self : shiftSheetGrid(self, sheet, 1, 0, col, count)
  }
)

/**
 * Deletes `count` columns starting at `atColumn` (1-based index or column letter like `"B"`),
 * shifting columns to the right, `<cols>` widths/visibility, formula references
 * (including shared formulas), merges, auto-filters, hyperlinks, comments,
 * validations, and conditional formatting left.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const deleteColumns: {
  (sheet: string, atColumn: number | string, count?: number): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, atColumn: number | string, count?: number): Workbook
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Workbook, sheet: string, atColumn: number | string, count = 1): Workbook => {
    const col = typeof atColumn === "string" ? parseColumn(atColumn) : atColumn
    validateGridEdit(col, count, maxExcelColumn, "Column")
    return count <= 0 ? self : shiftSheetGrid(self, sheet, 1, 0, col, -count)
  }
)

const xdrNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
const aNs = "http://schemas.openxmlformats.org/drawingml/2006/main"

/** The drawing of a sheet, which holds its images and charts, added when it has none. */
const drawingOf = (self: Workbook, sheet: string): { readonly package: Opc.Package; readonly drawingPath: string } => {
  const { path, xml } = getSheet(self, sheet)
  const existing = Opc.related(self.package, path, "drawing")[0]
  if (existing !== undefined) return { package: self.package, drawingPath: existing }
  const drawingPath = Opc.freePath(self.package, "xl/drawings/drawing")
  const pkg = Opc.addPart(self.package, path, {
    path: drawingPath,
    type: "drawing",
    contentType: "application/vnd.openxmlformats-officedocument.drawing+xml",
    xml: el("xdr:wsDr", { "xmlns:xdr": xdrNs, "xmlns:a": aNs, "xmlns:r": relationships })
  })
  const relId = Arr.filter(Opc.relationships(pkg, path), (rel) => rel.path === drawingPath)[0]!.id
  const nextSheet = insertSheetChild(xml, el("drawing", { "r:id": relId, "xmlns:r": relationships }))
  return { package: Opc.setXml(pkg, path, nextSheet), drawingPath }
}

/**
 * Embeds a PNG or JPEG image anchored to a cell on a worksheet (`xl/drawings/drawing*.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const addImage: {
  (sheet: string, bytes: Uint8Array, options: ImageOptions): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, bytes: Uint8Array, options: ImageOptions): Workbook
} = dual(4, (self: Workbook, sheet: string, bytes: Uint8Array, options: ImageOptions): Workbook => {
  const info = inspectImage(bytes)
  const { column, row } = parseAddress(options.address)
  const width = options.width ??
    (options.height === undefined ? info.width * 0.75 : options.height * (info.width / info.height))
  const height = options.height ?? width * (info.height / info.width)
  if (!Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height <= 0) {
    throw OfficeError.make({ reason: Unsupported.make({ message: "Image width and height must be positive" }) })
  }
  const cx = String(Math.round(width * 12_700))
  const cy = String(Math.round(height * 12_700))
  const { package: pkg, drawingPath } = drawingOf(self, sheet)
  const [pkgWithMedia, imgRelId] = Opc.addBinary(pkg, drawingPath, {
    prefix: "xl/media/image",
    extension: info.extension,
    type: "image",
    contentType: info.contentType,
    bytes
  })
  const curDr = Opc.getXml(pkgWithMedia, drawingPath) ??
    el("xdr:wsDr", { "xmlns:xdr": xdrNs, "xmlns:a": aNs, "xmlns:r": relationships })
  const picId = String(elements(curDr).length + 2)
  const anchor = el("xdr:oneCellAnchor", {}, [
    el("xdr:from", {}, [
      el("xdr:col", {}, [String(column - 1)]),
      el("xdr:colOff", {}, ["0"]),
      el("xdr:row", {}, [String(row - 1)]),
      el("xdr:rowOff", {}, ["0"])
    ]),
    el("xdr:ext", { cx, cy }),
    el("xdr:pic", {}, [
      el("xdr:nvPicPr", {}, [
        el("xdr:cNvPr", {
          id: picId,
          name: `Picture ${picId}`,
          ...(options.alt === undefined ? {} : { descr: options.alt })
        }),
        el("xdr:cNvPicPr", {}, [el("a:picLocks", { noChangeAspect: "1" })])
      ]),
      el("xdr:blipFill", {}, [
        el("a:blip", { "r:embed": imgRelId }),
        el("a:stretch", {}, [el("a:fillRect")])
      ]),
      el("xdr:spPr", {}, [
        el("a:xfrm", {}, [el("a:off", { x: "0", y: "0" }), el("a:ext", { cx, cy })]),
        el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])
      ])
    ]),
    el("xdr:clientData")
  ])
  return make(Opc.setXml(pkgWithMedia, drawingPath, withChildren(curDr, [...curDr.children, anchor])), self.main)
})

/** Splits `"H1"` or `"'Sheet name'!H1"` into a sheet and an address. */
const sheetAddress = (reference: string, sheet: string): { readonly sheet: string; readonly address: string } => {
  const match = /^(?:'((?:[^']|'')+)'|([^!']+))!(.+)$/.exec(reference)
  if (match === null) return { sheet, address: reference }
  return { sheet: match[1] === undefined ? match[2]! : Str.replaceAll("''", "'")(match[1]), address: match[3]! }
}

/**
 * Adds a chart to a worksheet, with its top left corner at a cell.
 *
 * **Details**
 *
 * `width` and `height` are in points (default 360 by 216, five inches by three).
 * Without `data`, the chart keeps its data to itself. With `data`, the address of a
 * cell such as `"H1"` or `"Data!A1"`, the chart's data is written as a table
 * starting there, with the series names along the top and the categories down the
 * left (a scatter series takes two columns, its `x` and its values), and the chart
 * is drawn from those cells, so editing them in Excel changes the chart. `name` is
 * the chart's name in Excel's selection pane (default `"Chart <n>"`).
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet, the chart is not one that can be written
 * (see `Chart.Chart`), or the table at `data` would overwrite a cell that holds a
 * formula or another value. It can be written over cells that hold the same data.
 *
 * **Example** (Charting data kept in cells)
 *
 * ```ts import.meta.vitest
 * import { Xlsx } from "@jpowersdev/effect-office"
 *
 * const workbook = Xlsx.empty.pipe(
 *   Xlsx.addSheet("Sales", []),
 *   Xlsx.addChart("Sales", {
 *     type: "line",
 *     categories: ["Jan", "Feb", "Mar"],
 *     series: [{ name: "Visits", values: [310, 285, 402] }]
 *   }, { address: "B2", data: "H1" })
 * )
 *
 * Xlsx.cell(workbook, "Sales", "I2").pipe((cell) => cell._tag === "Some" ? cell.value.value : null) // => 310
 * ```
 *
 * @stability experimental
 * @category editing
 * @since 0.6.0
 */
export const addChart: {
  (sheet: string, chart: Chart.Chart, options: {
    readonly address: string
    readonly width?: number | undefined
    readonly height?: number | undefined
    readonly data?: string | undefined
    readonly name?: string | undefined
  }): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, chart: Chart.Chart, options: {
    readonly address: string
    readonly width?: number | undefined
    readonly height?: number | undefined
    readonly data?: string | undefined
    readonly name?: string | undefined
  }): Workbook
} = dual(4, (self: Workbook, sheet: string, chart: Chart.Chart, options: {
  readonly address: string
  readonly width?: number | undefined
  readonly height?: number | undefined
  readonly data?: string | undefined
  readonly name?: string | undefined
}): Workbook => {
  ChartXml.validate(chart)
  const { column, row } = parseAddress(options.address)
  const width = options.width ?? 360
  const height = options.height ?? 216
  if (!Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height <= 0) {
    throw OfficeError.make({ reason: Unsupported.make({ message: "A chart's width and height must be positive" }) })
  }
  let workbook = self
  let source: ChartXml.Source | undefined
  if (options.data !== undefined) {
    const target = sheetAddress(options.data, sheet)
    const start = parseAddress(target.address)
    const name = self.pipe(sheetNames, Arr.findFirst(isNamed(target.sheet)), Option.getOrElse(() => target.sheet))
    getSheet(self, name)
    source = { sheet: name, column: start.column, row: start.row }
    const writes = Arr.flatMap(
      ChartXml.tableOf(chart),
      (cells, r) =>
        Arr.map(cells, (tableCell, c) => ({ address: formatAddress(start.column + c, start.row + r), tableCell }))
    )
    // The table may be written over cells that already hold the same data, and nothing else
    for (const { address, tableCell } of writes) {
      const existing = cell(self, name, address)
      if (
        Option.isSome(existing) &&
        (existing.value.formula !== undefined || existing.value.value !== tableCell.value)
      ) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `The chart's data would overwrite ${address} on "${name}", which holds something else`
          })
        })
      }
    }
    workbook = setCells(
      self,
      name,
      Record.fromEntries(Arr.map(writes, ({ address, tableCell }): readonly [string, Input] => [
        address,
        tableCell.format === undefined || tableCell.value === null
          ? tableCell.value
          : styled(tableCell.value, { format: tableCell.format })
      ]))
    )
  }
  // A series without a color takes one of the theme's, so a workbook without a theme gets one
  const themed = Opc.related(workbook.package, workbook.main, "theme").length > 0
    ? workbook
    : make(
      Opc.addPart(workbook.package, workbook.main, {
        path: Opc.freePath(workbook.package, "xl/theme/theme"),
        type: "theme",
        contentType: "application/vnd.openxmlformats-officedocument.theme+xml",
        xml: officeTheme
      }),
      workbook.main
    )
  const { package: pkg, drawingPath } = drawingOf(themed, sheet)
  const chartPath = Opc.freePath(pkg, "xl/charts/chart")
  const withChart = Opc.addPart(pkg, drawingPath, {
    path: chartPath,
    type: "chart",
    contentType: ChartXml.chartContentType,
    xml: ChartXml.chartSpace(chart, { source })
  })
  const relId = Arr.filter(Opc.relationships(withChart, drawingPath), (rel) => rel.path === chartPath)[0]!.id
  const drawing = Opc.getXml(withChart, drawingPath) ??
    el("xdr:wsDr", { "xmlns:xdr": xdrNs, "xmlns:a": aNs, "xmlns:r": relationships })
  const frameId = String(elements(drawing).length + 2)
  const anchor = el("xdr:oneCellAnchor", {}, [
    el("xdr:from", {}, [
      el("xdr:col", {}, [String(column - 1)]),
      el("xdr:colOff", {}, ["0"]),
      el("xdr:row", {}, [String(row - 1)]),
      el("xdr:rowOff", {}, ["0"])
    ]),
    el("xdr:ext", { cx: String(Math.round(width * 12_700)), cy: String(Math.round(height * 12_700)) }),
    el("xdr:graphicFrame", { macro: "" }, [
      el("xdr:nvGraphicFramePr", {}, [
        el("xdr:cNvPr", { id: frameId, name: options.name ?? `Chart ${Number(frameId) - 1}` }),
        el("xdr:cNvGraphicFramePr")
      ]),
      el("xdr:xfrm", {}, [el("a:off", { x: "0", y: "0" }), el("a:ext", { cx: "0", cy: "0" })]),
      el("a:graphic", {}, [
        el("a:graphicData", { uri: ChartXml.chartNs }, [
          el("c:chart", { "xmlns:c": ChartXml.chartNs, "xmlns:r": relationships, "r:id": relId })
        ])
      ])
    ]),
    el("xdr:clientData")
  ])
  return make(Opc.setXml(withChart, drawingPath, withChildren(drawing, [...drawing.children, anchor])), self.main)
})

/**
 * A chart on a worksheet: its name, the cell its top left corner is at, and the
 * chart.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface SheetChart {
  readonly name: string
  readonly address: string
  readonly chart: Chart.Chart
}

/** A cell's value as a chart shows it: dates as their serial numbers, and errors as missing. */
const chartValue = (value: Value | null): string | number | null =>
  value === null
    ? null
    : typeof value === "number" || typeof value === "string"
    ? value
    : typeof value === "boolean"
    ? (value ? "TRUE" : "FALSE")
    : DateTime.isDateTime(value)
    ? toSerial(DateTime.toEpochMillis(value), false)
    : null

/** The values of a one-column or one-row range such as `Sheet1!$B$2:$B$9`. */
const rangeValues = (self: Workbook, formula: string): ReadonlyArray<string | number | null> | undefined => {
  const match = /^(?:'((?:[^']|'')+)'|([^!']+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(formula)
  if (match === null) return undefined
  const name = match[1] === undefined ? match[2]! : Str.replaceAll("''", "'")(match[1])
  const found = findSheet(self, name)
  if (Result.isFailure(found)) return undefined
  const start = tryParseAddress(`${match[3]}${match[4]}`)
  const end = tryParseAddress(`${match[5] ?? match[3]}${match[6] ?? match[4]}`)
  if (start === undefined || end === undefined) return undefined
  if (start.column !== end.column && start.row !== end.row) return undefined
  const reader = makeReader(self)
  const values = new Map<string, string | number | null>()
  for (const r of rowsOf(found.success.xml)) {
    if (!Num.between(r.index, { minimum: start.row, maximum: end.row })) continue
    for (const c of cellsOf(r.element)) {
      if (!Num.between(c.index, { minimum: start.column, maximum: end.column })) continue
      values.set(formatAddress(c.index, r.index), chartValue(readValue(reader, c.element)))
    }
  }
  const length = Math.max(end.row - start.row, end.column - start.column) + 1
  if (length > 1_048_576) return undefined
  return Arr.makeBy(length, (i) => {
    const address = start.column === end.column
      ? formatAddress(start.column, start.row + i)
      : formatAddress(start.column + i, start.row)
    return values.get(address) ?? null
  })
}

/**
 * Reads the charts on a worksheet, in the order they are drawn.
 *
 * **Details**
 *
 * The data comes from the copy that the chart keeps of it, or, when it keeps none,
 * from the cells it refers to.
 *
 * **Gotchas**
 *
 * Throws when there is no such sheet. Charts of kinds that `Chart` has no model for
 * (radar, bubble, stock and surface charts) are left out. So are the parts of a
 * chart it has no field for, such as trendlines and 3-D effects, and plots it
 * cannot draw together with the chart's main one, such as a line over horizontal
 * bars. A title that PowerPoint or Excel fills in by itself reads as the text it
 * shows.
 *
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const charts: {
  (sheet: string): (self: Workbook) => ReadonlyArray<SheetChart>
  (self: Workbook, sheet: string): ReadonlyArray<SheetChart>
} = dual(2, (self: Workbook, sheet: string): ReadonlyArray<SheetChart> => {
  const { path } = getSheet(self, sheet)
  const drawingPath = Opc.related(self.package, path, "drawing")[0]
  const drawing = drawingPath === undefined ? undefined : Opc.getXml(self.package, drawingPath)
  if (drawingPath === undefined || drawing === undefined) return []
  const rels = Opc.relationships(self.package, drawingPath)
  return Arr.flatMap(elements(drawing), (anchor): ReadonlyArray<SheetChart> => {
    const frame = child(anchor, "xdr:graphicFrame")
    const reference = descend(frame, "a:graphic", "a:graphicData", "c:chart")
    const id = reference === undefined ? undefined : relationshipId(reference)
    const chartPath = Arr.filter(rels, (rel) => rel.id === id)[0]?.path
    const xml = chartPath === undefined ? undefined : Opc.getXml(self.package, chartPath)
    const read = xml === undefined ? undefined : ChartXml.readChart(xml, (formula) => rangeValues(self, formula))
    if (read === undefined) return []
    const from = child(anchor, "xdr:from")
    const column = Number(ownText(child(from, "xdr:col")))
    const row = Number(ownText(child(from, "xdr:row")))
    const address = anchor.name === "xdr:absoluteAnchor" || !Number.isInteger(column) || !Number.isInteger(row)
      ? "A1"
      : formatAddress(column + 1, row + 1)
    const name = descend(frame, "xdr:nvGraphicFramePr", "xdr:cNvPr")?.attributes.name ?? ""
    return [{ name, address, chart: read }]
  })
})

const lastRow = (sheet: Xml.Element): Position | undefined => {
  let best: Position | undefined
  for (const row of rowsOf(sheet)) {
    if (!Arr.some(elements(row.element), (cell) => cell.children.length > 0)) continue
    if (best === undefined || row.index > best.index) best = row
  }
  return best
}

const appendCells = (
  self: Workbook,
  sheet: string,
  rows: ReadonlyArray<ReadonlyArray<readonly [column: number, input: Input]>>,
  header: number | undefined
): Workbook => {
  const last = lastRow(getSheet(self, sheet).xml)
  const first = (last?.index ?? 0) + 1
  if (rows.length > 0 && first + rows.length - 1 > 1_048_576) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: `Cannot append ${rows.length} row(s) at row ${first}: exceeds Excel's 1048576-row limit`
      })
    })
  }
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
} = dual(
  3,
  (self: Workbook, sheet: string, rows: ReadonlyArray<ReadonlyArray<Input>>): Workbook =>
    appendCells(
      self,
      sheet,
      Arr.map(
        rows,
        (row) => Arr.filter(Arr.map(row, (input, index) => [index + 1, input] as const), ([, input]) => input !== null)
      ),
      undefined
    )
)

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

const tryOffice = <A>(f: () => A): Effect.Effect<A, OfficeError> =>
  Effect.try({
    try: f,
    catch: (cause) =>
      Schema.is(OfficeError)(cause)
        ? cause
        : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
  })

const readHeader = (reader: Reader, sheet: Xml.Element): Option.Option<Header> => {
  let best: Header | undefined
  for (const row of rowsOf(sheet)) {
    if (best !== undefined && row.index >= best.row) continue
    const columns = new Map<string, number>()
    for (const { element, index } of cellsOf(row.element)) {
      const value = readValue(reader, element)
      if (value === null) continue
      const name = Str.trim(Predicate.isTagged(value, "CellError") ? value.code : String(value))
      if (!columns.has(name)) columns.set(name, index)
    }
    if (columns.size > 0) best = { row: row.index, columns }
  }
  return Option.fromNullishOr(best)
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
    const found = yield* tryOffice(() => readHeader(reader, xml))
    if (Option.isNone(found)) return []
    const header = found.value
    const names = new Map(Arr.map([...header.columns], ([name, column]) => [column, name]))
    const decode = Schema.decodeUnknownEffect(schema, { errors: "all" })
    const dataRows = yield* tryOffice(() =>
      Arr.sortWith(
        Arr.filter(rowsOf(xml), (row) => row.index > header.row),
        (row: Position) => row.index,
        Num.Order
      )
    )
    const out: Array<S["Type"]> = []
    for (const row of dataRows) {
      const record = yield* tryOffice(() => {
        const rec: { [column: string]: Value } = {}
        for (const { element, index } of cellsOf(row.element)) {
          const name = names.get(index)
          const value = readValue(reader, element)
          if (name !== undefined && value !== null) {
            Object.defineProperty(rec, name, { value, enumerable: true, writable: true, configurable: true })
          }
        }
        return rec
      })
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
    const found = yield* tryOffice(() => readHeader(makeReader(self), xml))
    const workbook = Option.isSome(found)
      ? self
      : yield* tryOffice(() => appendRows(self, sheet, [Arr.map(fields, (field) => styled(field, { bold: true }))]))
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
    return yield* tryOffice(() => appendCells(workbook, sheet, cells, header.row))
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
    const rawGrid = yield* Effect.try({
      try: () => readRows(self, xml),
      catch: (cause) =>
        Schema.is(OfficeError)(cause)
          ? cause
          : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
    })
    const grid = Arr.map(rawGrid, (row) => Arr.map(row, formatCsvCell))
    return yield* encodeCsvGrid(grid, options)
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
    const rows = yield* decodeCsvGrid(csv, options)
    const parseNumbers = options?.parseNumbers ?? true
    return addSheet(self, name, Arr.map(rows, (row) => Arr.map(row, (v) => parseCsvCell(v, parseNumbers))))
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
export const decode: (bytes: Uint8Array) => Effect.Effect<Workbook, OfficeError> = Effect.fn(
  "Xlsx.decode"
)(
  function*(bytes: Uint8Array) {
    const workbook = yield* openFile("Workbook", bytes, { root: "workbook", xmlns: "xmlns", namespace })
    const sheets = Opc.related(workbook.package, workbook.main, "worksheet")
    const sheetExtras = Arr.flatMap(sheets, (s) => [
      ...Opc.related(workbook.package, s, "comments"),
      ...Opc.related(workbook.package, s, "drawing")
    ])
    const corePath = corePropsPath(workbook.package)
    const parsed = yield* Opc.parseParts(workbook.package, [
      ...sheets,
      ...Opc.related(workbook.package, workbook.main, "styles"),
      ...Opc.related(workbook.package, workbook.main, "theme"),
      ...Opc.related(workbook.package, workbook.main, "sharedStrings"),
      ...sheetExtras,
      ...(corePath === undefined ? [] : [corePath])
    ])
    // A chart that cannot be read is left as it is, and not listed by `charts`
    let pkg = parsed
    const drawings = Arr.flatMap(sheets, (s) => Opc.related(parsed, s, "drawing"))
    for (const chartPath of Arr.flatMap(drawings, (d) => Opc.related(parsed, d, "chart"))) {
      if (!pkg.parts.has(chartPath)) continue
      const before = pkg
      pkg = yield* Opc.parseParts(pkg, [chartPath]).pipe(Effect.orElseSucceed(() => before))
    }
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

/**
 * A worksheet whose rows are produced lazily by an Effect `Stream` for
 * constant-memory `.xlsx` generation via {@link encodeStream}.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface StreamSheet<E = never, R = never> {
  readonly name: string
  readonly rows: Stream.Stream<ReadonlyArray<Value | Formula | null>, E, R>
  readonly columns?: Readonly<Record<string, number | ColumnOptions>> | undefined
  readonly freeze?: { readonly rows?: number | undefined; readonly columns?: number | undefined } | undefined
  readonly headerStyle?: CellStyle | undefined
}

/**
 * Workbook-level options for {@link encodeStream}.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface StreamWorkbookOptions {
  readonly metadata?: Metadata | undefined
  /** The font of cells that do not set one, as {@link setDefaultFont} takes it. */
  readonly defaultFont?: { readonly font?: string | undefined; readonly size?: number | undefined } | undefined
}

const escapeStreamXmlText = (text: string): string =>
  pipe(
    sanitizeXml10(text),
    Str.replaceAll("&", "&amp;"),
    Str.replaceAll("<", "&lt;"),
    Str.replaceAll(">", "&gt;"),
    Str.replaceAll("\r", "&#13;")
  )

const serializeStreamRow = (
  rowIndex: number,
  row: ReadonlyArray<Value | Formula | null>,
  dateStyleId: number,
  dateTimeStyleId: number,
  headerStyleId: number | undefined,
  headerDateStyleId: number | undefined,
  headerDateTimeStyleId: number | undefined
): Effect.Effect<string, OfficeError> => {
  let cellsXml = ""
  const rowStyleId = rowIndex === 1 ? headerStyleId : undefined
  for (let colIdx = 0; colIdx < row.length; colIdx++) {
    const value = row[colIdx]
    if (value === null || value === undefined) continue
    const addr = formatAddress(colIdx + 1, rowIndex)
    if (typeof value === "string") {
      const sanitized = sanitizeXml10(value)
      const escaped = escapeStreamXmlText(sanitized)
      const sAttr = rowStyleId === undefined ? "" : ` s="${rowStyleId}"`
      const spaceAttr = /^\s|\s$|\n|\r|\t/.test(sanitized) ? " xml:space=\"preserve\"" : ""
      cellsXml += `<c r="${addr}"${sAttr} t="inlineStr"><is><t${spaceAttr}>${escaped}</t></is></c>`
    } else if (typeof value === "number") {
      if (!Number.isFinite(value)) {
        return Effect.fail(
          OfficeError.make({
            reason: Unsupported.make({ message: `Streamed cell ${addr} cannot hold non-finite number ${value}` })
          })
        )
      }
      const sAttr = rowStyleId === undefined ? "" : ` s="${rowStyleId}"`
      cellsXml += `<c r="${addr}"${sAttr}><v>${value}</v></c>`
    } else if (typeof value === "boolean") {
      const sAttr = rowStyleId === undefined ? "" : ` s="${rowStyleId}"`
      cellsXml += `<c r="${addr}"${sAttr} t="b"><v>${value ? "1" : "0"}</v></c>`
    } else if (DateTime.isDateTime(value)) {
      const ms = DateTime.toEpochMillis(value)
      const serial = toSerial(ms, false)
      const isDateOnly = ms % 86_400_000 === 0
      const styleId = rowIndex === 1
        ? (isDateOnly ? (headerDateStyleId ?? dateStyleId) : (headerDateTimeStyleId ?? dateTimeStyleId))
        : (isDateOnly ? dateStyleId : dateTimeStyleId)
      cellsXml += `<c r="${addr}" s="${styleId}"><v>${serial}</v></c>`
    } else if (value._tag === "Formula") {
      const sAttr = rowStyleId === undefined ? "" : ` s="${rowStyleId}"`
      const body = escapeStreamXmlText(Str.replace(/^=/, "")(value.formula))
      cellsXml += `<c r="${addr}"${sAttr}><f>${body}</f></c>`
    } else {
      const sAttr = rowStyleId === undefined ? "" : ` s="${rowStyleId}"`
      cellsXml += `<c r="${addr}"${sAttr} t="e"><v>${escapeStreamXmlText(value.code)}</v></c>`
    }
  }
  return Effect.succeed(cellsXml.length === 0 ? "" : `<row r="${rowIndex}">${cellsXml}</row>`)
}

const streamWorksheetXml = <E, R>(
  headerXml: string,
  footerXml: string,
  rows: Stream.Stream<ReadonlyArray<Value | Formula | null>, E, R>,
  dateStyleId: number,
  dateTimeStyleId: number,
  headerStyleId: number | undefined,
  headerDateStyleId: number | undefined,
  headerDateTimeStyleId: number | undefined
): Stream.Stream<Uint8Array, OfficeError | E, R> =>
  Stream.suspend(() => {
    let rowIndex = 0
    let buf = headerXml
    const flushThreshold = 65_536
    const body = rows.pipe(
      Stream.mapEffect((row): Effect.Effect<Uint8Array | undefined, OfficeError> => {
        rowIndex++
        if (rowIndex > maxExcelRow) {
          return Effect.fail(
            OfficeError.make({
              reason: Unsupported.make({
                message: `Streamed worksheet exceeds Excel's maximum row count (${maxExcelRow})`
              })
            })
          )
        }
        if (row.length > maxExcelColumn) {
          return Effect.fail(
            OfficeError.make({
              reason: Unsupported.make({
                message: `Streamed worksheet row ${rowIndex} exceeds Excel's maximum column count (${maxExcelColumn})`
              })
            })
          )
        }
        return Effect.map(
          serializeStreamRow(
            rowIndex,
            row,
            dateStyleId,
            dateTimeStyleId,
            headerStyleId,
            headerDateStyleId,
            headerDateTimeStyleId
          ),
          (rowXml) => {
            if (rowXml.length > 0) buf += rowXml
            if (buf.length >= flushThreshold) {
              const chunk = utf8Encode(buf)
              buf = ""
              return chunk
            }
            return undefined
          }
        )
      }),
      Stream.filter((chunk): chunk is Uint8Array => chunk !== undefined)
    )
    const tail = Stream.fromEffect(
      Effect.sync(() => {
        const chunk = utf8Encode(`${buf}${footerXml}`)
        buf = ""
        return chunk
      })
    )
    return Stream.concat(body, tail)
  })

/**
 * Streams one or more worksheets directly into `.xlsx` bytes with O(1) row
 * memory using Effect's streaming `Zip.encode()` channel.
 *
 * **Details**
 *
 * Each worksheet's `rows` stream is serialized row-by-row into ~64 KiB XML
 * chunks using inline strings (`t="inlineStr"`) so neither a shared-strings
 * table nor an in-memory XML DOM is buffered for row data. Supports strings,
 * numbers, booleans, `DateTime.Utc` (formatted as ISO dates), formulas, error
 * cells, nulls, column widths/visibility, frozen panes, optional first-row
 * header styling, and workbook metadata.
 *
 * @stability experimental
 * @category encoding
 * @since 0.3.0
 */
export const encodeStream = <E = never, R = never>(
  sheets: ReadonlyArray<StreamSheet<E, R>>,
  options?: StreamWorkbookOptions
): Stream.Stream<Uint8Array, OfficeError | E, R> =>
  Stream.fromEffect(
    Effect.gen(function*() {
      if (sheets.length === 0) {
        return yield* OfficeError.make({
          reason: Unsupported.make({ message: "A workbook needs at least one sheet" })
        })
      }
      const skeleton = yield* Effect.try({
        try: () => {
          let wb = options?.metadata === undefined ? empty : setMetadata(empty, options.metadata)
          if (options?.defaultFont !== undefined) wb = setDefaultFont(wb, options.defaultFont)
          const [wbDate, dateStyleId] = ensureStyle(wb, 0, { date: "date" })
          const [wbDateTime, dateTimeStyleId] = ensureStyle(wbDate, 0, { date: "dateTime" })
          wb = wbDateTime
          const sheetSpecs: Array<{
            readonly path: string
            readonly spec: StreamSheet<E, R>
            readonly headerStyleId: number | undefined
            readonly headerDateStyleId: number | undefined
            readonly headerDateTimeStyleId: number | undefined
          }> = []
          for (const spec of sheets) {
            wb = addSheet(wb, spec.name, [])
            if (spec.columns !== undefined) wb = setColumns(wb, spec.name, spec.columns)
            if (spec.freeze !== undefined) wb = freezePanes(wb, spec.name, spec.freeze)
            let headerStyleId: number | undefined = undefined
            let headerDateStyleId: number | undefined = undefined
            let headerDateTimeStyleId: number | undefined = undefined
            if (spec.headerStyle !== undefined) {
              const [nextWb, id] = ensureStyle(wb, 0, spec.headerStyle)
              wb = nextWb
              headerStyleId = id
              if (spec.headerStyle.format !== undefined) {
                headerDateStyleId = id
                headerDateTimeStyleId = id
              } else {
                const [wbHd, hdId] = ensureStyle(wb, id, { date: "date" })
                const [wbHdt, hdtId] = ensureStyle(wbHd, id, { date: "dateTime" })
                wb = wbHdt
                headerDateStyleId = hdId
                headerDateTimeStyleId = hdtId
              }
            }
            sheetSpecs.push({
              path: getSheet(wb, spec.name).path,
              spec,
              headerStyleId,
              headerDateStyleId,
              headerDateTimeStyleId
            })
          }
          wb = recalculate(wb, true)
          return { wb, dateStyleId, dateTimeStyleId, sheetSpecs }
        },
        catch: (err) =>
          Schema.is(OfficeError)(err)
            ? err
            : OfficeError.make({ reason: Unsupported.make({ message: String(err) }) })
      })

      const streamedByPath = new Map(Arr.map(skeleton.sheetSpecs, (s) => [s.path, s] as const))
      const entries: Array<Zip.ContentEntry | Zip.Entry<OfficeError | E, R>> = []
      const ctPath = "[Content_Types].xml"
      const ctPart = skeleton.wb.package.parts.get(ctPath)
      const orderedParts = ctPart === undefined
        ? [...skeleton.wb.package.parts.entries()]
        : [[ctPath, ctPart] as const, ...Arr.filter([...skeleton.wb.package.parts.entries()], ([p]) => p !== ctPath)]
      for (const [partPath, part] of orderedParts) {
        const streamed = streamedByPath.get(partPath)
        if (streamed !== undefined && part.xml !== undefined) {
          // Omit `<dimension>` because final bounds are unknown before streaming
          const sheetXml = withChildren(part.xml, Arr.filter(elements(part.xml), (n) => n.name !== "dimension"))
          const rendered = yield* print(partPath, sheetXml)
          const openTag = "<sheetData>"
          const emptyPair = "<sheetData></sheetData>"
          const selfClosing = "<sheetData/>"
          let headerXml: string
          let footerXml: string
          if (Str.includes(emptyPair)(rendered)) {
            const idx = Option.getOrElse(Str.indexOf(emptyPair)(rendered), () => 0)
            headerXml = `${Str.slice(0, idx)(rendered)}${openTag}`
            footerXml = `</sheetData>${Str.slice(idx + emptyPair.length)(rendered)}`
          } else {
            const idx = Option.getOrElse(Str.indexOf(selfClosing)(rendered), () => 0)
            headerXml = `${Str.slice(0, idx)(rendered)}${openTag}`
            footerXml = `</sheetData>${Str.slice(idx + selfClosing.length)(rendered)}`
          }
          entries.push(
            Zip.fileStream(
              partPath,
              streamWorksheetXml(
                headerXml,
                footerXml,
                streamed.spec.rows,
                skeleton.dateStyleId,
                skeleton.dateTimeStyleId,
                streamed.headerStyleId,
                streamed.headerDateStyleId,
                streamed.headerDateTimeStyleId
              )
            )
          )
        } else if (part.xml !== undefined) {
          const text = yield* print(partPath, part.xml)
          entries.push(Zip.file(partPath, text))
        } else if (part.bytes !== undefined) {
          entries.push(Zip.file(partPath, part.bytes))
        }
      }
      return entries
    })
  ).pipe(
    Stream.flatMap((entries) =>
      Stream.fromIterable(entries).pipe(
        Stream.pipeThroughChannel(Zip.encode()),
        Stream.mapError((err): OfficeError | E =>
          Zip.isZipError(err)
            ? OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) })
            : err
        )
      )
    )
  )

const maxStreamRelEntryBytes = 4 * 1024 * 1024
const maxStreamMetaEntryBytes = 32 * 1024 * 1024
const maxStreamMetaTotalBytes = 64 * 1024 * 1024
const maxStreamRowChars = 16 * 1024 * 1024

const collectBoundedZipEntry = (
  entry: Zip.Entry<Zip.ZipError>,
  maxEntryBytes: number,
  budget: { remaining: number }
): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.suspend(() => {
    const chunks: Array<Uint8Array> = []
    let entryBytes = 0
    return entry.body.pipe(
      Stream.mapEffect((chunk) => {
        entryBytes += chunk.length
        if (entryBytes > maxEntryBytes) {
          return Effect.fail(
            OfficeError.make({
              reason: Unsupported.make({
                message:
                  `Archive entry "${entry.header.path}" exceeds the maximum metadata size (${maxEntryBytes} bytes)`
              })
            })
          )
        }
        if (chunk.length > budget.remaining) {
          return Effect.fail(
            OfficeError.make({
              reason: Unsupported.make({
                message:
                  `Archive metadata exceeds the aggregate decompressed size limit (${maxStreamMetaTotalBytes} bytes)`
              })
            })
          )
        }
        budget.remaining -= chunk.length
        chunks.push(chunk)
        return Effect.void
      }),
      Stream.runDrain,
      Effect.mapBoth({
        onFailure: (err) =>
          Schema.is(OfficeError)(err)
            ? err
            : OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) }),
        onSuccess: () => Bytes.concat(chunks)
      })
    )
  })

const collectSelectedParts = (
  bytes: Uint8Array,
  select: (path: string) => number | undefined,
  budget: { remaining: number }
): Effect.Effect<Map<string, Opc.Part>, OfficeError> =>
  Effect.gen(function*() {
    const parts = new Map<string, Opc.Part>()
    yield* Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.mapError((err) => OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) })),
      Stream.mapEffect((entry) => {
        if (entry.header.type !== "File") return Effect.void
        const limit = select(entry.header.path)
        if (limit === undefined) return Effect.void
        return collectBoundedZipEntry(entry, limit, budget).pipe(
          Effect.map((data) => {
            parts.set(entry.header.path, { bytes: data })
          })
        )
      }),
      Stream.runDrain
    )
    return parts
  })

const openStreamSheet = (
  bytes: Uint8Array,
  sheet?: string
): Effect.Effect<{ readonly reader: Reader; readonly sheetPath: string; readonly sheetName: string }, OfficeError> =>
  Effect.gen(function*() {
    const budget = { remaining: maxStreamMetaTotalBytes }
    // Pass 1: collect only package/workbook relationship manifests and [Content_Types].xml
    const relParts = yield* collectSelectedParts(
      bytes,
      (path) => path === "[Content_Types].xml" || Str.endsWith(".rels")(path) ? maxStreamRelEntryBytes : undefined,
      budget
    )
    const relPaths = Arr.filter(Arr.fromIterable(relParts.keys()), Str.endsWith(".rels"))
    const basePkg: Opc.Package = { parts: relParts }
    const toParse = relParts.has("[Content_Types].xml") ? ["[Content_Types].xml", ...relPaths] : relPaths
    const parsedMeta = yield* Opc.parseParts(basePkg, toParse)
    const main = Opc.related(parsedMeta, "", "officeDocument")[0]
    if (main === undefined) {
      return yield* OfficeError.make({
        reason: Unsupported.make({ message: "Archive is not a spreadsheet workbook" })
      })
    }
    const stylesPath = Opc.related(parsedMeta, main, "styles")[0]
    const sharedPath = Opc.related(parsedMeta, main, "sharedStrings")[0]
    const needed = new Set<string>([
      main,
      ...(stylesPath === undefined ? [] : [stylesPath]),
      ...(sharedPath === undefined ? [] : [sharedPath])
    ])
    // Pass 2: collect ONLY workbook.xml, styles.xml, and sharedStrings.xml (never unused XML parts)
    const metaXmlParts = yield* collectSelectedParts(
      bytes,
      (path) => needed.has(path) ? maxStreamMetaEntryBytes : undefined,
      budget
    )
    const mergedParts = new Map(parsedMeta.parts)
    for (const [k, v] of metaXmlParts) mergedParts.set(k, v)
    const extraParts = Arr.fromIterable(needed)
    const fullPkg = yield* Opc.parseParts({ parts: mergedParts }, extraParts)
    const wb = make(fullPkg, main)
    const allSheets = sheetElements(wb)
    if (allSheets.length === 0) {
      return yield* OfficeError.make({ reason: NotFound.make({ message: "Workbook has no sheets" }) })
    }
    const targetEl = sheet === undefined
      ? allSheets[0]
      : Arr.filter(allSheets, (s) => isNamed(sheet)(s.attributes.name ?? ""))[0]
    if (targetEl === undefined) {
      return yield* OfficeError.make({
        reason: NotFound.make({
          message: `There is no sheet "${sheet}", only: ${wb.pipe(sheetNames, Arr.join(", "))}`
        })
      })
    }
    const sheetName = targetEl.attributes.name ?? ""
    const rid = relationshipId(targetEl)
    const sheetPath = Arr.filter(Opc.relationships(fullPkg, main), (rel) => rel.id === rid)[0]?.path
    if (sheetPath === undefined) {
      return yield* OfficeError.make({ reason: NotFound.make({ message: `"${sheetName}" is not a sheet of cells` }) })
    }
    return { reader: makeReader(wb), sheetPath, sheetName }
  })

const xmlLocalName = (name: string): string => {
  const colon = Option.getOrUndefined(Str.indexOf(":")(name))
  return colon === undefined ? name : Str.slice(colon + 1)(name)
}

const smlNamespaces = new Set([
  "",
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  "http://purl.oclc.org/ooxml/spreadsheetml/main"
])

const attrsCharSize = (attrs: Readonly<Record<string, string>>): number => {
  let total = 0
  for (const [k, v] of Record.toEntries(attrs)) {
    total += k.length + v.length + 4
  }
  return total
}

const streamSheetRowElements = (
  bytes: Uint8Array,
  sheetPath: string
): Stream.Stream<Xml.Element, OfficeError> =>
  Stream.suspend(() => {
    let found = false
    let sawWorksheetRoot = false
    let sawSheetData = false
    const rowsStream = Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.mapError((err) => OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) })),
      Stream.flatMap(
        (entry): Stream.Stream<Xml.Element, OfficeError> => {
          if (entry.header.type !== "File" || entry.header.path !== sheetPath) return Stream.empty
          found = true
          return Stream.suspend(() => {
            const pathStack: Array<string> = []
            const rowStack: Array<{
              name: string
              attributes: Readonly<Record<string, string>>
              children: Array<string | Xml.Element>
            }> = []
            let rootNamespace: string | undefined = undefined
            let rowCellCount = 0
            let rowCharCount = 0
            return entry.body.pipe(
              Stream.pipeThroughChannel(Xml.decode({ namespaces: "strict" })),
              Stream.mapError((err) =>
                Zip.isZipError(err)
                  ? OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) })
                  : OfficeError.make({
                    reason: InvalidXml.make({ path: sheetPath, message: `${sheetPath}: ${err.message}`, cause: err })
                  })
              ),
              Stream.mapEffect((ev): Effect.Effect<Option.Option<Xml.Element>, OfficeError> =>
                tryOffice(() => {
                  if (ev._tag === "StartElement") {
                    const local = ev.localName ?? xmlLocalName(ev.name)
                    const ns = ev.namespace ?? ""
                    const isSml = pathStack.length === 0 ? smlNamespaces.has(ns) : ns === rootNamespace
                    const pathKey = isSml ? local : `{${ns}}${local}`
                    if (pathStack.length === 0) {
                      if (!isSml || local !== "worksheet") {
                        throw OfficeError.make({
                          reason: Unsupported.make({
                            message: `Worksheet "${sheetPath}" root must be <worksheet>, got <${ev.name}>`
                          })
                        })
                      }
                      rootNamespace = ns
                      sawWorksheetRoot = true
                    } else if (
                      pathStack.length === 1 && pathStack[0] === "worksheet" && isSml && local === "sheetData"
                    ) {
                      sawSheetData = true
                    }
                    if (rowStack.length > 0) {
                      if (rowStack.length === 1 && isSml && local === "c") {
                        rowCellCount++
                        if (rowCellCount > maxExcelColumn) {
                          throw OfficeError.make({
                            reason: Unsupported.make({
                              message: `Worksheet row exceeds Excel's maximum column count (${maxExcelColumn})`
                            })
                          })
                        }
                      }
                      rowCharCount += pathKey.length + 2 + attrsCharSize(ev.attributes)
                      if (rowCharCount > maxStreamRowChars) {
                        throw OfficeError.make({
                          reason: Unsupported.make({
                            message: `Worksheet row exceeds the maximum streaming row size (${maxStreamRowChars} chars)`
                          })
                        })
                      }
                      rowStack.push({ name: pathKey, attributes: ev.attributes, children: [] })
                    } else if (
                      pathStack.length === 2 &&
                      pathStack[0] === "worksheet" &&
                      pathStack[1] === "sheetData" &&
                      isSml &&
                      local === "row"
                    ) {
                      rowCellCount = 0
                      rowCharCount = 5 + attrsCharSize(ev.attributes)
                      if (rowCharCount > maxStreamRowChars) {
                        throw OfficeError.make({
                          reason: Unsupported.make({
                            message: `Worksheet row exceeds the maximum streaming row size (${maxStreamRowChars} chars)`
                          })
                        })
                      }
                      rowStack.push({ name: "row", attributes: ev.attributes, children: [] })
                    }
                    pathStack.push(pathKey)
                    return Option.none()
                  }
                  if (ev._tag === "Text") {
                    if (rowStack.length > 0) {
                      rowCharCount += ev.text.length
                      if (rowCharCount > maxStreamRowChars) {
                        throw OfficeError.make({
                          reason: Unsupported.make({
                            message: `Worksheet row exceeds the maximum streaming row size (${maxStreamRowChars} chars)`
                          })
                        })
                      }
                      rowStack[rowStack.length - 1]!.children.push(ev.text)
                    }
                    return Option.none()
                  }
                  if (ev._tag === "EndElement") {
                    pathStack.pop()
                    if (rowStack.length > 0) {
                      const finished = rowStack.pop()!
                      const node: Xml.Element = {
                        name: finished.name,
                        attributes: finished.attributes,
                        children: finished.children
                      }
                      if (rowStack.length > 0) {
                        rowStack[rowStack.length - 1]!.children.push(node)
                        return Option.none()
                      }
                      return Option.some(node)
                    }
                  }
                  return Option.none()
                })
              ),
              Stream.filterMap((opt) => Option.isSome(opt) ? Result.succeed(opt.value) : Result.failVoid)
            )
          })
        },
        { concurrency: 1 }
      )
    )
    const checkFound = Stream.fromEffect(
      Effect.suspend(() => {
        if (!found) {
          return Effect.fail(
            OfficeError.make({ reason: NotFound.make({ message: `Missing worksheet part "${sheetPath}"` }) })
          )
        }
        if (!sawWorksheetRoot || !sawSheetData) {
          return Effect.fail(
            OfficeError.make({
              reason: Unsupported.make({ message: `Worksheet "${sheetPath}" is missing <worksheet>/<sheetData>` })
            })
          )
        }
        return Effect.void
      })
    ).pipe(Stream.drain)
    return Stream.concat(rowsStream, checkFound)
  })

const parseStreamRowIndex = (rowEl: Xml.Element, cursorRow: number): number => {
  const rawR = rowEl.attributes.r
  const rowIdx = rawR === undefined ? cursorRow : parseRowIndex(rawR)
  if (!Number.isInteger(rowIdx) || rowIdx < 1 || rowIdx > maxExcelRow) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: `Worksheet row index must be an integer in 1..${maxExcelRow}, got ${rowIdx}`
      })
    })
  }
  if (rowIdx < cursorRow) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: `Streamed worksheet rows must be strictly increasing (row ${rowIdx} after ${cursorRow - 1})`
      })
    })
  }
  return rowIdx
}

/**
 * Streams the rows of an `.xlsx` worksheet one `<row>` element at a time without
 * loading the worksheet XML DOM into memory.
 *
 * **Details**
 *
 * Parses only workbook metadata (`workbook.xml`, `styles.xml`, `sharedStrings.xml`,
 * and relationships), then inflates and parses the target worksheet incrementally
 * through `effect/encoding/Zip` and `effect/encoding/Xml`. When `sheet` is omitted,
 * the first worksheet is streamed.
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const streamRows = (
  bytes: Uint8Array,
  sheet?: string
): Stream.Stream<ReadonlyArray<Value | null>, OfficeError> =>
  Stream.fromEffect(openStreamSheet(bytes, sheet)).pipe(
    Stream.flatMap(({ reader, sheetPath }) =>
      Stream.suspend(() => {
        let cursorRow = 1
        let lastEmittedRow = 0
        return streamSheetRowElements(bytes, sheetPath).pipe(
          Stream.mapEffect((rowEl): Effect.Effect<ReadonlyArray<ReadonlyArray<Value | null>>, OfficeError> =>
            tryOffice(() => {
              const rowIdx = parseStreamRowIndex(rowEl, cursorRow)
              cursorRow = rowIdx + 1
              const out: Array<Value | null> = []
              for (const { element, index } of cellsOf(rowEl)) {
                if (!Number.isInteger(index) || index < 1 || index > maxExcelColumn) {
                  throw OfficeError.make({
                    reason: Unsupported.make({
                      message: `Worksheet cell column ${index} exceeds Excel's maximum column count (${maxExcelColumn})`
                    })
                  })
                }
                const val = readValue(reader, element)
                if (val === null) continue
                while (out.length < index - 1) out.push(null)
                out[index - 1] = val
              }
              if (out.length === 0) return []
              const blanks = rowIdx > lastEmittedRow + 1 ? rowIdx - lastEmittedRow - 1 : 0
              lastEmittedRow = Math.max(lastEmittedRow, rowIdx)
              if (blanks === 0) return [out]
              const emptyRow: ReadonlyArray<Value | null> = []
              const emitted: Array<ReadonlyArray<Value | null>> = []
              for (let i = 0; i < blanks; i++) emitted.push(emptyRow)
              emitted.push(out)
              return emitted
            })
          ),
          Stream.flatMap((batch) => Stream.fromIterable(batch))
        )
      })
    )
  )

/**
 * Streams schema-validated records from an `.xlsx` worksheet without buffering
 * the worksheet DOM in memory.
 *
 * **Details**
 *
 * The first non-empty row names the columns; every subsequent row with at least
 * one value in a named column is decoded lazily through `schema`. A `SchemaError`
 * pinpoints each invalid cell by address (such as `Sales!B4`).
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const streamRecords = <S extends RecordSchema>(
  bytes: Uint8Array,
  sheet: string,
  schema: S
): Stream.Stream<S["Type"], OfficeError | Schema.SchemaError, S["DecodingServices"]> =>
  Stream.fromEffect(openStreamSheet(bytes, sheet)).pipe(
    Stream.flatMap(({ reader, sheetName, sheetPath }) =>
      Stream.suspend(() => {
        const decode = Schema.decodeUnknownEffect(schema, { errors: "all" })
        let header: Header | undefined = undefined
        let names: Map<number, string> | undefined = undefined
        let cursorRow = 1
        return streamSheetRowElements(bytes, sheetPath).pipe(
          Stream.mapEffect(
            (rowEl): Effect.Effect<Option.Option<S["Type"]>, OfficeError | Schema.SchemaError, S["DecodingServices"]> =>
              Effect.gen(function*() {
                const rowIdx = yield* tryOffice(() => parseStreamRowIndex(rowEl, cursorRow))
                cursorRow = rowIdx + 1
                if (header === undefined) {
                  const found = yield* tryOffice(() => {
                    const columns = new Map<string, number>()
                    for (const { element, index } of cellsOf(rowEl)) {
                      const value = readValue(reader, element)
                      if (value === null) continue
                      const name = Str.trim(Predicate.isTagged(value, "CellError") ? value.code : String(value))
                      if (!columns.has(name)) columns.set(name, index)
                    }
                    return columns
                  })
                  if (found.size > 0) {
                    header = { row: rowIdx, columns: found }
                    names = new Map(Arr.map([...found], ([name, col]) => [col, name]))
                  }
                  return Option.none()
                }
                const currentHeader = header
                const currentNames = names!
                const record = yield* tryOffice(() => {
                  const rec: { [column: string]: Value } = {}
                  for (const { element, index } of cellsOf(rowEl)) {
                    const name = currentNames.get(index)
                    const value = readValue(reader, element)
                    if (name !== undefined && value !== null) {
                      Object.defineProperty(rec, name, {
                        value,
                        enumerable: true,
                        writable: true,
                        configurable: true
                      })
                    }
                  }
                  return rec
                })
                if (Record.keys(record).length === 0) return Option.none()
                const decoded = yield* decode(record).pipe(
                  Effect.mapError((error) =>
                    new Schema.SchemaError(locate(error.issue, sheetName, rowIdx, currentHeader))
                  )
                )
                return Option.some(decoded)
              })
          ),
          Stream.filterMap((opt) => Option.isSome(opt) ? Result.succeed(opt.value) : Result.failVoid)
        )
      })
    )
  )
