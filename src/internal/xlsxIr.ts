import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import * as Xlsx from "../Xlsx.ts"
import type { IrAlign, IrDocument, IrInline } from "./document.ts"

const parseAddress = (address: string): { readonly col: number; readonly row: number } => {
  const match = /^([A-Z]+)(\d+)$/.exec(address)
  if (match === null) return { col: 0, row: 0 }
  let col = 0
  for (const ch of match[1]!) {
    col = col * 26 + (Option.getOrElse(Str.charCodeAt(0)(ch), () => 65) - 64)
  }
  const row = Option.getOrElse(Num.parse(match[2]!), () => 1)
  return { col: col - 1, row: row - 1 }
}

const formatValue = (value: Xlsx.Value | null): string => {
  if (value === null) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") return String(value)
  if (typeof value === "boolean") return value ? "true" : "false"
  if (DateTime.isDateTime(value)) return DateTime.formatIso(value)
  return value.code
}

export const readXlsxSheet = (workbook: Xlsx.Workbook, sheet: string): IrDocument => {
  const cells = Xlsx.cells(workbook, sheet)
  if (cells.length === 0) return { metadata: { title: sheet }, blocks: [] }

  let maxRow = 0
  let maxCol = 0
  const parsed = Arr.map(cells, (cell) => {
    const pos = parseAddress(cell.address)
    if (pos.row > maxRow) maxRow = pos.row
    if (pos.col > maxCol) maxCol = pos.col
    return { ...pos, cell }
  })

  const grid: Array<Array<string>> = Arr.makeBy(maxRow + 1, () => Arr.makeBy(maxCol + 1, () => ""))
  const numericCounts = Arr.makeBy(maxCol + 1, () => 0)
  const totalCounts = Arr.makeBy(maxCol + 1, () => 0)

  for (const { cell, col, row } of parsed) {
    grid[row]![col] = formatValue(cell.value)
    if (row > 0 && cell.value !== null) {
      totalCounts[col]! += 1
      if (typeof cell.value === "number") numericCounts[col]! += 1
    }
  }

  const toInline = (text: string): ReadonlyArray<IrInline> => text.length === 0 ? [] : [{ _tag: "Text", text }]
  const headers = Arr.map(grid[0]!, toInline)
  const align: ReadonlyArray<IrAlign> = Arr.makeBy(
    maxCol + 1,
    (c) => totalCounts[c]! > 0 && numericCounts[c]! === totalCounts[c]! ? "right" : undefined
  )
  const rows = Arr.map(Arr.drop(grid, 1), (row) => Arr.map(row, toInline))

  return {
    metadata: { title: sheet },
    blocks: [{ _tag: "Table", headers, align, rows }]
  }
}
