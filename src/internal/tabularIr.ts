import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import type * as Csv from "effect/encoding/Csv"
import * as Schema from "effect/Schema"
import * as Ods from "../Ods.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import * as Xlsx from "../Xlsx.ts"
import { decodeCsvGrid, isNumericText } from "./csv.ts"
import { type IrAlign, type IrDocument, type IrInline, makeDocument } from "./document.ts"

const maxRectangularCells = 500_000

export interface TabularBudget {
  remaining: number
}

export const makeTabularBudget = (): TabularBudget => ({ remaining: maxRectangularCells })

const toInline = (text: string): ReadonlyArray<IrInline> => text.length === 0 ? [] : [{ _tag: "Text", text }]

const tableFromStringGrid = (
  grid: ReadonlyArray<ReadonlyArray<string>>,
  title?: string,
  budget: TabularBudget = makeTabularBudget()
): IrDocument => {
  if (grid.length === 0) return makeDocument([], title === undefined ? undefined : { title })
  const cols = Arr.reduce(grid, 0, (max, r) => Math.max(max, r.length))
  if (cols === 0) return makeDocument([], title === undefined ? undefined : { title })
  if (cols > Math.floor(budget.remaining / grid.length)) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message:
          `Table grid (${grid.length} rows x ${cols} columns) exceeds the maximum conversion size (${maxRectangularCells} cells)`
      })
    })
  }
  budget.remaining -= grid.length * cols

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
  return makeDocument([{ _tag: "Table", headers, align, rows }], title === undefined ? undefined : { title })
}

export const readCsv = (
  csv: string,
  options?: { readonly delimiter?: string | undefined; readonly ignoreEmptyLines?: boolean | undefined }
): Effect.Effect<IrDocument, Csv.CsvError | OfficeError> =>
  Effect.flatMap(decodeCsvGrid(csv, options), (grid) =>
    Effect.try({
      try: () => tableFromStringGrid(grid),
      catch: (cause) =>
        Schema.is(OfficeError)(cause)
          ? cause
          : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
    }))

const formatCell = (value: Xlsx.Value | null): string => {
  if (value === null) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") return String(value)
  if (typeof value === "boolean") return value ? "true" : "false"
  if (DateTime.isDateTime(value)) return DateTime.formatIso(value)
  return value.code
}

export const readXlsxSheet = (
  workbook: Xlsx.Workbook,
  sheet: string,
  budget?: TabularBudget
): IrDocument => tableFromStringGrid(workbook.pipe(Xlsx.rows(sheet), Arr.map(Arr.map(formatCell))), sheet, budget)

export const readOdsSheet = (
  workbook: Ods.Workbook,
  sheet: string,
  budget?: TabularBudget
): IrDocument => tableFromStringGrid(workbook.pipe(Ods.rows(sheet), Arr.map(Arr.map(formatCell))), sheet, budget)
