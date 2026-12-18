/**
 * Create, read, and edit OpenDocument Spreadsheet (`.ods`) workbooks.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Csv from "effect/encoding/Csv"
import type * as Xml from "effect/encoding/Xml"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Record from "effect/Record"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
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
 * Schema whose encoded form is a record of cell values, used by `records` and
 * `appendRecords`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type RecordSchema = Schema.Top & { readonly Encoded: { readonly [column: string]: CellValue | undefined } }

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

const isOfficeError = Schema.is(OfficeError)
const formatCsvCell = (value: CellValue): string => {
  if (value === null) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") return String(value)
  return value ? "TRUE" : "FALSE"
}

/**
 * Reads the rows of a sheet as typed records using an Effect `Schema`. The
 * first non-empty row names the columns.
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
    const grid = yield* Effect.try({
      try: () => rows(self, sheet),
      catch: (cause) =>
        isOfficeError(cause) ? cause : OfficeError.make({ reason: NotFound.make({ message: String(cause) }) })
    })
    const headerIndex = Option.getOrUndefined(Arr.findFirstIndex(grid, (r) => Arr.some(r, (v) => v !== null)))
    if (headerIndex === undefined) return []
    const headerRow = grid[headerIndex]!
    const names = new Map<number, string>()
    for (let c = 0; c < headerRow.length; c++) {
      const h = headerRow[c]
      if (typeof h === "string" && Str.trim(h).length > 0) names.set(c, h)
    }
    const decodeRow = Schema.decodeUnknownEffect(schema, { errors: "all" })
    const out: Array<S["Type"]> = []
    for (let r = headerIndex + 1; r < grid.length; r++) {
      const row = grid[r]!
      const record: { [column: string]: CellValue } = {}
      for (const [col, name] of names) {
        const val = row[col]
        if (val !== undefined && val !== null) record[name] = val
      }
      if (Record.keys(record).length === 0) continue
      const decoded = yield* decodeRow(record)
      out.push(decoded)
    }
    return out
  })
)

/**
 * Appends typed records to a sheet using an Effect `Schema`, matching fields
 * to columns by header (adding a header row when the sheet is empty).
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const appendRecords: {
  <S extends RecordSchema>(
    sheet: string,
    schema: S,
    items: ReadonlyArray<S["Type"]>
  ): (self: Workbook) => Effect.Effect<Workbook, OfficeError | Schema.SchemaError, S["EncodingServices"]>
  <S extends RecordSchema>(
    self: Workbook,
    sheet: string,
    schema: S,
    items: ReadonlyArray<S["Type"]>
  ): Effect.Effect<Workbook, OfficeError | Schema.SchemaError, S["EncodingServices"]>
} = dual(
  4,
  Effect.fnUntraced(function*<S extends RecordSchema>(
    self: Workbook,
    sheet: string,
    schema: S,
    items: ReadonlyArray<S["Type"]>
  ) {
    const encodeRow = Schema.encodeEffect(schema)
    const encodedRows: ReadonlyArray<S["Encoded"]> = yield* Effect.forEach(items, (item) => encodeRow(item), {
      concurrency: 1
    })
    const fields = Arr.dedupe(Arr.flatMap(encodedRows, (r) => Record.keys(r)))
    if (fields.length === 0) return self
    const existing = yield* Effect.try({
      try: () => rows(self, sheet),
      catch: (cause) =>
        isOfficeError(cause) ? cause : OfficeError.make({ reason: NotFound.make({ message: String(cause) }) })
    })
    const headerRow = Arr.findFirst(existing, (r) => Arr.some(r, (v) => v !== null))
    const columns = Option.isSome(headerRow)
      ? Arr.filter(headerRow.value, (v): v is string => typeof v === "string" && Str.trim(v).length > 0)
      : fields
    const missing = Arr.filter(fields, (f) => !Arr.contains(columns, f))
    if (Arr.isReadonlyArrayNonEmpty(missing)) {
      const message = `${sheet} has no column named ${Arr.join(missing, " or ")}`
      return yield* OfficeError.make({ reason: NotFound.make({ message }) })
    }
    const toAppend: Array<ReadonlyArray<CellValue>> = [
      ...(Option.isSome(headerRow) ? [] : [columns]),
      ...Arr.map(encodedRows, (rec) => Arr.map(columns, (col) => rec[col] ?? null))
    ]
    const lower = Str.toLowerCase(sheet)
    return make(
      mapBody(self.pkg, "office:spreadsheet", (body) => ({
        ...body,
        children: Arr.map(body.children, (node) =>
          typeof node !== "string" &&
            node.name === "table:table" &&
            Str.toLowerCase(node.attributes["table:name"] ?? "") === lower
            ? {
              ...node,
              children: [
                ...node.children,
                ...Arr.map(toAppend, (row) => el("table:table-row", {}, Arr.map(row, makeCellElement)))
              ]
            }
            : node)
      }))
    )
  })
)

/**
 * Exports a sheet to CSV (or TSV when `delimiter: "\t"`) using
 * `effect/encoding/Csv`.
 *
 * **Details**
 *
 * Set `bom: true` to prepend a UTF-8 BOM (`\uFEFF`) for Excel on Windows.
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
    const data = yield* Effect.try({
      try: () => rows(self, sheet),
      catch: (cause) =>
        isOfficeError(cause) ? cause : OfficeError.make({ reason: NotFound.make({ message: String(cause) }) })
    })
    if (data.length === 0) return options?.bom === true ? "\uFEFF" : ""
    const maxCol = Arr.reduce(data, 0, (max, r) => Math.max(max, r.length))
    const grid = Arr.map(data, (row) => Arr.makeBy(maxCol, (c) => formatCsvCell(row[c] ?? null)))
    const body = yield* Stream.fromIterable(grid).pipe(
      Stream.pipeThroughChannel(Csv.encodeString({ delimiter: options?.delimiter, newline: options?.newline })),
      Stream.runCollect,
      Effect.map(Arr.join(""))
    )
    return options?.bom === true ? `\uFEFF${body}` : body
  })
)

/**
 * Adds a sheet populated from CSV (or TSV) text, parsed with
 * `effect/encoding/Csv`.
 *
 * **Details**
 *
 * Numeric strings (`"42"`, `"3.14"`) are stored as numbers unless
 * `parseNumbers` is `false`.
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
    const parsed = yield* Stream.make(csv).pipe(
      Stream.pipeThroughChannel(
        Csv.decodeString({
          delimiter: options?.delimiter,
          ignoreEmptyLines: options?.ignoreEmptyLines ?? true
        })
      ),
      Stream.runCollect
    )
    const parseNumbers = options?.parseNumbers ?? true
    const toCell = (value: string): CellValue => {
      if (value === "") return null
      if (parseNumbers && /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value)) {
        const n = Number(value)
        if (Number.isFinite(n)) return n
      }
      return value
    }
    return yield* Effect.try({
      try: () => addSheet(self, name, Arr.map(parsed, (row) => Arr.map(row, toCell))),
      catch: (cause) =>
        isOfficeError(cause) ? cause : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
    })
  })
)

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
