/** Tables as a grid of cells with merged areas, and as rows of cells that span others, as most formats write them. */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import { OfficeError, Unsupported } from "../OfficeError.ts"

export interface MergedArea {
  readonly row: number
  readonly column: number
  readonly rowSpan: number
  readonly colSpan: number
}

export interface SpanCell<A> {
  readonly value: A
  readonly rowSpan: number
  readonly colSpan: number
}

export interface Grid<A> {
  readonly rows: ReadonlyArray<ReadonlyArray<A>>
  readonly merged: ReadonlyArray<MergedArea>
}

const maxCoveredCells = 500_000

const tooLarge = () =>
  OfficeError.make({
    reason: Unsupported.make({ message: `Merged cells cover more than the maximum of ${maxCoveredCells} cells` })
  })

const isMerged = (area: { readonly rowSpan: number; readonly colSpan: number }): boolean =>
  area.rowSpan > 1 || area.colSpan > 1

/** Removes the columns that no cell starts in, which wide spans leave behind. */
export const dropUnusedColumns = <A>(grid: Grid<A>, used: ReadonlySet<number>): Grid<A> => {
  const columns = Arr.reduce(grid.rows, 0, (max, row) => Math.max(max, row.length))
  if (used.size === columns) return grid
  // The place of each column among those that are kept
  const places: Array<number> = [0]
  for (let column = 0; column < columns; column++) places.push(places[column]! + (used.has(column) ? 1 : 0))
  const placeOf = (column: number) => places[Math.min(column, columns)]!
  return {
    rows: Arr.map(grid.rows, (row) => Arr.filter(row, (_, column) => used.has(column))),
    merged: Arr.filter(
      Arr.map(grid.merged, (area) => ({
        ...area,
        column: placeOf(area.column),
        colSpan: placeOf(area.column + area.colSpan) - placeOf(area.column)
      })),
      isMerged
    )
  }
}

/**
 * Places rows of cells on a grid as a browser does: a cell goes to the first column that no
 * cell above reaches into. `empty` fills the cells that others cover.
 */
export const placeCells = <A>(rows: ReadonlyArray<ReadonlyArray<SpanCell<A>>>, empty: A): Grid<A> => {
  const covered = new Set<string>()
  const used = new Set<number>()
  const merged: Array<MergedArea> = []
  const placed = Arr.map(rows, (cells, row) => {
    const out: Array<A> = []
    for (const cell of cells) {
      while (covered.has(`${row},${out.length}`)) out.push(empty)
      const column = out.length
      const rowSpan = Num.clamp(cell.rowSpan, { minimum: 1, maximum: rows.length - row })
      let colSpan = 1
      while (colSpan < cell.colSpan && !covered.has(`${row},${column + colSpan}`)) colSpan++
      if (rowSpan * colSpan - 1 > maxCoveredCells - covered.size) throw tooLarge()
      for (let r = row; r < row + rowSpan; r++) {
        for (let c = column; c < column + colSpan; c++) {
          if (r !== row || c !== column) covered.add(`${r},${c}`)
        }
      }
      used.add(column)
      out.push(cell.value)
      for (let c = 1; c < colSpan; c++) out.push(empty)
      if (rowSpan > 1 || colSpan > 1) merged.push({ row, column, rowSpan, colSpan })
    }
    while (covered.has(`${row},${out.length}`)) out.push(empty)
    return out
  })
  return dropUnusedColumns({ rows: placed, merged }, used)
}

/**
 * The cells of each row that no merged area covers. Areas are cut to the grid, and one that
 * overlaps an earlier area is left out.
 */
export const spanCells = <A>(
  grid: { readonly rows: ReadonlyArray<ReadonlyArray<A>>; readonly merged?: ReadonlyArray<MergedArea> | undefined },
  empty: A
): ReadonlyArray<ReadonlyArray<SpanCell<A> & { readonly column: number }>> => {
  const columns = Arr.reduce(grid.rows, 0, (max, row) => Math.max(max, row.length))
  const covered = new Set<string>()
  const areas = new Map<string, MergedArea>()
  const lastArea = new Map<number, number>()
  for (const area of grid.merged ?? []) {
    const { column, row } = area
    if (!Number.isInteger(row) || !Number.isInteger(column) || row < 0 || column < 0) continue
    const rowSpan = Math.min(Math.trunc(area.rowSpan), grid.rows.length - row)
    const colSpan = Math.min(Math.trunc(area.colSpan), columns - column)
    if (!(rowSpan >= 1 && colSpan >= 1) || !isMerged({ rowSpan, colSpan })) continue
    if (rowSpan * colSpan > maxCoveredCells - covered.size) throw tooLarge()
    const cells: Array<string> = []
    for (let r = row; r < row + rowSpan; r++) {
      for (let c = column; c < column + colSpan; c++) cells.push(`${r},${c}`)
    }
    if (Arr.some(cells, (cell) => covered.has(cell) || areas.has(cell))) continue
    areas.set(cells[0]!, { row, column, rowSpan, colSpan })
    for (const cell of Arr.drop(cells, 1)) covered.add(cell)
    lastArea.set(row, Math.max(lastArea.get(row) ?? 0, column + 1))
  }
  return Arr.map(grid.rows, (cells, row) => {
    const out: Array<SpanCell<A> & { readonly column: number }> = []
    const end = Math.max(cells.length, lastArea.get(row) ?? 0)
    for (let column = 0; column < end; column++) {
      const key = `${row},${column}`
      if (covered.has(key)) continue
      const area = areas.get(key)
      out.push({
        value: cells[column] ?? empty,
        column,
        rowSpan: area?.rowSpan ?? 1,
        colSpan: area?.colSpan ?? 1
      })
    }
    return out
  })
}
