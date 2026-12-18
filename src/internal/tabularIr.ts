import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import type * as Csv from "effect/encoding/Csv"
import * as Ods from "../Ods.ts"
import * as Xlsx from "../Xlsx.ts"
import { decodeCsvGrid } from "./csv.ts"
import type { IrAlign, IrDocument, IrInline } from "./document.ts"

const toInline = (text: string): ReadonlyArray<IrInline> => text.length === 0 ? [] : [{ _tag: "Text", text }]

const isNumericText = (text: string): boolean => /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(text)

const tableFromStringGrid = (
  grid: ReadonlyArray<ReadonlyArray<string>>,
  title?: string
): IrDocument => {
  if (grid.length === 0) return title === undefined ? { blocks: [] } : { metadata: { title }, blocks: [] }
  const cols = Arr.reduce(grid, 0, (max, r) => Math.max(max, r.length))
  if (cols === 0) return title === undefined ? { blocks: [] } : { metadata: { title }, blocks: [] }

  const bodyRows = Arr.drop(grid, 1)
  const align: ReadonlyArray<IrAlign> = Arr.makeBy(cols, (c) => {
    let total = 0
    let numeric = 0
    for (const row of bodyRows) {
      const val = row[c] ?? ""
      if (val.length === 0) continue
      total++
      if (isNumericText(val)) numeric++
    }
    return total > 0 && numeric === total ? "right" : undefined
  })

  const headers = Arr.makeBy(cols, (c) => toInline(grid[0]![c] ?? ""))
  const rows = Arr.map(bodyRows, (row) => Arr.makeBy(cols, (c) => toInline(row[c] ?? "")))
  return {
    ...(title === undefined ? {} : { metadata: { title } }),
    blocks: [{ _tag: "Table", headers, align, rows }]
  }
}

export const readCsv = (
  csv: string,
  options?: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }
): Effect.Effect<IrDocument, Csv.CsvError> =>
  Effect.map(decodeCsvGrid(csv, options), (grid) => tableFromStringGrid(grid))

const formatXlsxCell = (value: Xlsx.Value | null): string => {
  if (value === null) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") return String(value)
  if (typeof value === "boolean") return value ? "true" : "false"
  if (DateTime.isDateTime(value)) return DateTime.formatIso(value)
  return value.code
}

export const readXlsxSheet = (workbook: Xlsx.Workbook, sheet: string): IrDocument => {
  const data = Xlsx.rows(workbook, sheet)
  const grid = Arr.map(data, (row) => Arr.map(row, formatXlsxCell))
  return tableFromStringGrid(grid, sheet)
}

const formatOdsCell = (value: Ods.CellValue): string => {
  if (value === null) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") return String(value)
  return value ? "true" : "false"
}

export const readOdsSheet = (workbook: Ods.Workbook, sheet: string): IrDocument => {
  const data = Ods.rows(workbook, sheet)
  const grid = Arr.map(data, (row) => Arr.map(row, formatOdsCell))
  return tableFromStringGrid(grid, sheet)
}
