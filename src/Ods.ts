/**
 * Create, read, and edit OpenDocument Spreadsheet (`.ods`) workbooks.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Str from "effect/String"
import {
  collectOdfText,
  decodeOdf,
  encodeOdf,
  getBody,
  makeOdfPackage,
  mapBody,
  type OdfPackage
} from "./internal/odf.ts"
import { childrenNamed, el } from "./internal/xml.ts"
import { NotFound, OfficeError, Unsupported } from "./OfficeError.ts"

const mimeType = "application/vnd.oasis.opendocument.spreadsheet"

/**
 * A cell value in an OpenDocument spreadsheet.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type CellValue = string | number | boolean | null

/**
 * An immutable OpenDocument Spreadsheet (`.ods`) workbook.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Workbook extends Pipeable.Pipeable {
  readonly _tag: "OdsWorkbook"
  readonly pkg: OdfPackage
}

const make = (pkg: OdfPackage): Workbook => ({
  _tag: "OdsWorkbook",
  pkg,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * An empty OpenDocument spreadsheet workbook.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Workbook = make(makeOdfPackage(mimeType, "office:spreadsheet"))

const tableElements = (wb: Workbook): ReadonlyArray<Xml.Element> =>
  childrenNamed(getBody(wb.pkg, "office:spreadsheet"), "table:table")

/**
 * Lists the sheet names in the workbook, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const sheetNames = (wb: Workbook): ReadonlyArray<string> =>
  wb.pipe(tableElements, Arr.map((t) => t.attributes["table:name"] ?? ""))

const readCell = (cell: Xml.Element): CellValue => {
  const type = cell.attributes["office:value-type"]
  if (type === "float" || type === "percentage" || type === "currency") {
    const raw = cell.attributes["office:value"]
    const parsed = raw === undefined ? Option.none() : Num.parse(raw)
    return Option.isSome(parsed) ? parsed.value : collectOdfText(cell)
  }
  if (type === "boolean") {
    return cell.attributes["office:boolean-value"] === "true"
  }
  const text = collectOdfText(cell)
  return text.length === 0 && type === undefined ? null : text
}

/**
 * Reads all rows of a named sheet as arrays of `CellValue`.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const rows: {
  (sheet: string): (self: Workbook) => ReadonlyArray<ReadonlyArray<CellValue>>
  (self: Workbook, sheet: string): ReadonlyArray<ReadonlyArray<CellValue>>
} = dual(2, (self: Workbook, sheet: string): ReadonlyArray<ReadonlyArray<CellValue>> => {
  const lower = Str.toLowerCase(sheet)
  const found = self.pipe(
    tableElements,
    Arr.filter((t) => Str.toLowerCase(t.attributes["table:name"] ?? "") === lower)
  )[0]
  if (found === undefined) {
    throw OfficeError.make({ reason: NotFound.make({ message: `There is no sheet "${sheet}"` }) })
  }
  const result: Array<ReadonlyArray<CellValue>> = []
  for (const tr of childrenNamed(found, "table:table-row")) {
    const rowRepeat = Option.getOrElse(Num.parse(tr.attributes["table:number-rows-repeated"] ?? "1"), () => 1)
    const cells: Array<CellValue> = []
    for (const tc of childrenNamed(tr, "table:table-cell")) {
      const colRepeat = Option.getOrElse(Num.parse(tc.attributes["table:number-columns-repeated"] ?? "1"), () => 1)
      const val = readCell(tc)
      if (val === null && colRepeat > 64) continue
      const count = Math.min(colRepeat, 1024)
      for (let i = 0; i < count; i++) cells.push(val)
    }
    while (cells.length > 0 && cells[cells.length - 1] === null) cells.pop()
    if (cells.length === 0 && rowRepeat > 64) continue
    const repeat = cells.length === 0 ? Math.min(rowRepeat, 64) : Math.min(rowRepeat, 1024)
    for (let r = 0; r < repeat; r++) result.push(cells)
  }
  while (result.length > 0 && result[result.length - 1]!.length === 0) result.pop()
  return result
})

const makeCellElement = (value: CellValue): Xml.Element => {
  if (value === null) return el("table:table-cell")
  if (typeof value === "number") {
    return el("table:table-cell", { "office:value-type": "float", "office:value": String(value) }, [
      el("text:p", {}, [String(value)])
    ])
  }
  if (typeof value === "boolean") {
    return el(
      "table:table-cell",
      { "office:value-type": "boolean", "office:boolean-value": value ? "true" : "false" },
      [el("text:p", {}, [value ? "TRUE" : "FALSE"])]
    )
  }
  return el("table:table-cell", { "office:value-type": "string" }, [el("text:p", {}, [value])])
}

/**
 * Adds a sheet populated with rows to an `.ods` workbook.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const addSheet: {
  (name: string, data: ReadonlyArray<ReadonlyArray<CellValue>>): (self: Workbook) => Workbook
  (self: Workbook, name: string, data: ReadonlyArray<ReadonlyArray<CellValue>>): Workbook
} = dual(3, (self: Workbook, name: string, data: ReadonlyArray<ReadonlyArray<CellValue>>): Workbook => {
  const lower = Str.toLowerCase(name)
  if (self.pipe(sheetNames, Arr.some((s) => Str.toLowerCase(s) === lower))) {
    throw OfficeError.make({ reason: Unsupported.make({ message: `There already is a sheet "${name}"` }) })
  }
  const cols = Math.max(1, ...Arr.map(data, (r) => r.length))
  const tableEl = el("table:table", { "table:name": name }, [
    el("table:table-column", { "table:number-columns-repeated": String(cols) }),
    ...Arr.map(data, (row) => el("table:table-row", {}, Arr.map(row, makeCellElement)))
  ])
  return make(
    mapBody(self.pkg, "office:spreadsheet", (body) => ({
      ...body,
      children: [...body.children, tableEl]
    }))
  )
})

/**
 * Removes a sheet by name.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const removeSheet: {
  (name: string): (self: Workbook) => Workbook
  (self: Workbook, name: string): Workbook
} = dual(2, (self: Workbook, name: string): Workbook => {
  const lower = Str.toLowerCase(name)
  return make(
    mapBody(self.pkg, "office:spreadsheet", (body) => ({
      ...body,
      children: Arr.filter(
        body.children,
        (node) =>
          typeof node === "string" || node.name !== "table:table" ||
          Str.toLowerCase(node.attributes["table:name"] ?? "") !== lower
      )
    }))
  )
})

/**
 * Reads an OpenDocument Spreadsheet (`.ods`) file.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Workbook, OfficeError> =>
  Effect.map(decodeOdf(bytes, mimeType, "office:spreadsheet"), make)

/**
 * Writes an OpenDocument Spreadsheet (`.ods`) file.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Workbook): Effect.Effect<Uint8Array, OfficeError> => encodeOdf(self.pkg)
