/**
 * Create, read, and edit OpenDocument Spreadsheet (`.ods`) workbooks.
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
import * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import { decodeCsvGrid, encodeCsvGrid, parseCsvCell } from "./internal/csv.ts"
import { formatAddress } from "./internal/cells.ts"
import {
  addAutomaticStyle,
  automaticStyleNames,
  collectOdfText,
  decodeOdf,
  encodeOdf,
  ensureAutomaticStyle,
  getBody,
  makeOdfBudget,
  makeOdfPackage,
  mapBody,
  odfCount,
  type OdfExpansionBudget,
  type OdfMetadata,
  type OdfPackage,
  odfSpans,
  readOdfMetadata,
  rowContainerTags,
  tableRowElements,
  writeOdfMetadata
} from "./internal/odf.ts"
import { utf8Decode, utf8Encode } from "./internal/text.ts"
import { child, childrenNamed, descendants, el, elements, print, sanitizeXml10, withChildren } from "./internal/xml.ts"
import { InvalidArchive, InvalidXml, MissingPart, NotFound, OfficeError, Unsupported } from "./OfficeError.ts"

const mimeType = "application/vnd.oasis.opendocument.spreadsheet"

/**
 * Workbook metadata stored in `meta.xml`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Metadata = OdfMetadata

/**
 * A cell value in an OpenDocument spreadsheet.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type CellValue = string | number | boolean | null

/**
 * An OpenFormula cell expression with an optional cached value.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Formula {
  readonly _tag: "Formula"
  readonly formula: string
  readonly value?: CellValue | undefined
}

/**
 * Visual styling for an `.ods` cell.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface CellStyle {
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly color?: string | undefined
  readonly fill?: string | undefined
  readonly align?: "left" | "center" | "right" | undefined
}

/**
 * A styled or spanning cell for `Ods.addSheet`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface StyledCell {
  readonly _tag: "StyledCell"
  readonly value: CellValue
  readonly formula?: string | undefined
  readonly style?: CellStyle | undefined
  readonly colSpan?: number | undefined
  readonly rowSpan?: number | undefined
}

/**
 * Anything accepted in a sheet row passed to `Ods.addSheet`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type CellInput = CellValue | Formula | StyledCell

/**
 * A formula cell read from a sheet (1-based `row` and `col`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface FormulaEntry {
  readonly row: number
  readonly col: number
  readonly formula: string
}

/**
 * A workbook-level named range (`table:named-range`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface NamedRange {
  readonly name: string
  readonly range: string
  readonly baseCell?: string | undefined
}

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

/**
 * Creates an OpenFormula cell (e.g. `Ods.formula("SUM([.B2:.C2])", 220)`),
 * optionally with a cached value.
 *
 * **Details**
 *
 * OpenFormula wraps cell references in square brackets with a leading dot
 * (e.g. `[.A1]`, `[.B2:.C2]`, `[$Sheet2.A1]`). The `of:=` prefix is added
 * automatically when omitted.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const formula = (expression: string, value?: CellValue): Formula => ({
  _tag: "Formula",
  formula: expression,
  ...(value === undefined ? {} : { value })
})

/**
 * Creates a styled or spanning cell for `Ods.addSheet`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const cell = (
  value: CellValue,
  options?: Omit<StyledCell, "_tag" | "value">
): StyledCell => ({ _tag: "StyledCell", value, ...options })

/**
 * Reads the workbook's metadata (`meta.xml`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (wb: Workbook): Metadata => readOdfMetadata(wb.pkg)

/**
 * Updates the workbook's metadata (`meta.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setMetadata: {
  (meta: Metadata): (self: Workbook) => Workbook
  (self: Workbook, meta: Metadata): Workbook
} = dual(2, (self: Workbook, meta: Metadata): Workbook => make(writeOdfMetadata(self.pkg, meta)))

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

const readCell = (cell: Xml.Element, budget: OdfExpansionBudget): CellValue => {
  const type = cell.attributes["office:value-type"]
  if (type === "float" || type === "percentage" || type === "currency") {
    const raw = cell.attributes["office:value"]
    const parsed = raw === undefined ? Option.none() : Num.parse(raw)
    return Option.isSome(parsed) ? parsed.value : collectOdfText(cell, budget)
  }
  if (type === "boolean") {
    return cell.attributes["office:boolean-value"] === "true"
  }
  const text = collectOdfText(cell, budget)
  return text.length === 0 && type === undefined ? null : text
}

const cellTextLen = (value: CellValue): number =>
  value === null ? 1 : typeof value === "string" ? value.length + 1 : String(value).length + 1

const colContainerTags = new Set(["table:table-header-columns", "table:table-columns", "table:table-column-group"])
const preColumnTags = new Set([
  "table:title",
  "table:desc",
  "table:table-source",
  "office:dde-source",
  "table:scenario",
  "office:forms",
  "table:shapes",
  "table:table-protection",
  "loext:table-protection"
])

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
  const budget = makeOdfBudget()
  const maxExpandedRows = budget.rows
  const maxExpandedCells = budget.cells
  const emptyRow: ReadonlyArray<CellValue> = []
  const result: Array<ReadonlyArray<CellValue>> = []
  let pendingEmptyRows = 0
  for (const tr of tableRowElements(found)) {
    const rawRowRepeat = Option.getOrElse(Num.parse(tr.attributes["table:number-rows-repeated"] ?? "1"), () => 1)
    const rowRepeat = Number.isFinite(rawRowRepeat) ? Math.max(1, Math.trunc(rawRowRepeat)) : 1
    const cells: Array<CellValue> = []
    let pendingEmptyCols = 0
    let rowChars = 0
    for (const tc of elements(tr)) {
      if (tc.name !== "table:table-cell" && tc.name !== "table:covered-table-cell") continue
      const rawColRepeat = Option.getOrElse(Num.parse(tc.attributes["table:number-columns-repeated"] ?? "1"), () => 1)
      const colRepeat = Number.isFinite(rawColRepeat) ? Math.max(1, Math.trunc(rawColRepeat)) : 1
      const val = tc.name === "table:covered-table-cell" ? null : readCell(tc, budget)
      if (val === null) {
        pendingEmptyCols = Math.min(pendingEmptyCols + colRepeat, maxExpandedCells + 1)
        continue
      }
      const extraColCells = pendingEmptyCols + (colRepeat - 1)
      if (extraColCells > budget.cells) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Sheet "${sheet}" exceeds the maximum expanded cell limit (${maxExpandedCells})`
          })
        })
      }
      const stride = cellTextLen(val)
      if (colRepeat > 1 && colRepeat - 1 > Math.floor((budget.chars - pendingEmptyCols) / stride)) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Sheet "${sheet}" exceeds the maximum expanded text limit`
          })
        })
      }
      if (pendingEmptyCols > budget.chars) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Sheet "${sheet}" exceeds the maximum expanded text limit`
          })
        })
      }
      budget.cells -= extraColCells
      budget.chars -= pendingEmptyCols + (colRepeat - 1) * stride
      rowChars += pendingEmptyCols + colRepeat * stride
      for (let i = 0; i < pendingEmptyCols; i++) cells.push(null)
      pendingEmptyCols = 0
      for (let i = 0; i < colRepeat; i++) cells.push(val)
    }
    if (cells.length === 0) {
      pendingEmptyRows = Math.min(pendingEmptyRows + rowRepeat, maxExpandedRows + 1)
      continue
    }
    const extraRows = pendingEmptyRows + (rowRepeat - 1)
    if (extraRows > budget.rows) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `Sheet "${sheet}" exceeds the maximum expanded row limit (${maxExpandedRows})`
        })
      })
    }
    if (rowRepeat > 1) {
      const extraRowRepeats = rowRepeat - 1
      if (extraRowRepeats > Math.floor(budget.cells / cells.length)) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Sheet "${sheet}" exceeds the maximum expanded cell limit (${maxExpandedCells})`
          })
        })
      }
      const rowStride = Math.max(1, rowChars)
      if (extraRowRepeats > Math.floor(budget.chars / rowStride)) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Sheet "${sheet}" exceeds the maximum expanded text limit`
          })
        })
      }
      budget.cells -= extraRowRepeats * cells.length
      budget.chars -= extraRowRepeats * rowStride
    }
    budget.rows -= extraRows
    for (let r = 0; r < pendingEmptyRows; r++) result.push(emptyRow)
    pendingEmptyRows = 0
    for (let r = 0; r < rowRepeat; r++) result.push(cells)
  }
  return result
})

const normalizeHex = (color: string): string => Str.startsWith("#")(color) ? color : `#${color}`

const makeCellStyleElement = (name: string, style: CellStyle): Xml.Element => {
  const cellProps: { [k: string]: string } = {}
  const textProps: { [k: string]: string } = {}
  const paraProps: { [k: string]: string } = {}
  if (style.fill !== undefined) cellProps["fo:background-color"] = normalizeHex(style.fill)
  if (style.bold === true) textProps["fo:font-weight"] = "bold"
  if (style.italic === true) textProps["fo:font-style"] = "italic"
  if (style.color !== undefined) textProps["fo:color"] = normalizeHex(style.color)
  if (style.align !== undefined) {
    paraProps["fo:text-align"] = style.align === "left" ? "start" : style.align === "right" ? "end" : "center"
  }
  return el("style:style", { "style:name": name, "style:family": "table-cell" }, [
    ...(Record.keys(cellProps).length > 0 ? [el("style:table-cell-properties", cellProps)] : []),
    ...(Record.keys(paraProps).length > 0 ? [el("style:paragraph-properties", paraProps)] : []),
    ...(Record.keys(textProps).length > 0 ? [el("style:text-properties", textProps)] : [])
  ])
}

const styleKey = (style: CellStyle): string =>
  `${style.bold === true ? "b" : ""}|${style.italic === true ? "i" : ""}|${style.color ?? ""}|${style.fill ?? ""}|${
    style.align ?? ""
  }`

const formatOpenFormula = (expr: string): string => {
  const trimmed = Str.trim(expr)
  if (Str.startsWith("of:")(trimmed)) return trimmed
  return Str.startsWith("=")(trimmed) ? `of:${trimmed}` : `of:=${trimmed}`
}

const stripOpenFormula = (raw: string): string => {
  const noPrefix = Str.startsWith("of:")(raw) ? Str.slice(3)(raw) : raw
  return Str.startsWith("=")(noPrefix) ? Str.slice(1)(noPrefix) : noPrefix
}

const makeCellElement = (
  value: CellValue,
  extraAttrs: { readonly [name: string]: string } = {}
): Xml.Element => {
  if (value === null) return el("table:table-cell", extraAttrs)
  if (typeof value === "number") {
    return el("table:table-cell", { "office:value-type": "float", "office:value": String(value), ...extraAttrs }, [
      el("text:p", {}, [String(value)])
    ])
  }
  if (typeof value === "boolean") {
    return el(
      "table:table-cell",
      { "office:value-type": "boolean", "office:boolean-value": value ? "true" : "false", ...extraAttrs },
      [el("text:p", {}, [value ? "TRUE" : "FALSE"])]
    )
  }
  return el("table:table-cell", { "office:value-type": "string", ...extraAttrs }, [el("text:p", {}, [value])])
}

/**
 * Lists the merged ranges of a sheet, such as `["A1:C1"]`.
 *
 * @stability experimental
 * @category accessors
 * @since 0.8.0
 */
export const mergedCells: {
  (sheet: string): (self: Workbook) => ReadonlyArray<string>
  (self: Workbook, sheet: string): ReadonlyArray<string>
} = dual(2, (self: Workbook, sheet: string): ReadonlyArray<string> => {
  const lower = Str.toLowerCase(sheet)
  const found = self.pipe(
    tableElements,
    Arr.filter((t) => Str.toLowerCase(t.attributes["table:name"] ?? "") === lower)
  )[0]
  if (found === undefined) {
    throw OfficeError.make({ reason: NotFound.make({ message: `There is no sheet "${sheet}"` }) })
  }
  const out: Array<string> = []
  let row = 1
  for (const tr of tableRowElements(found)) {
    let column = 1
    for (const tc of elements(tr)) {
      if (tc.name !== "table:table-cell" && tc.name !== "table:covered-table-cell") continue
      const { colSpan, rowSpan } = odfSpans(tc)
      if (colSpan > 1 || rowSpan > 1) {
        out.push(`${formatAddress(column, row)}:${formatAddress(column + colSpan - 1, row + rowSpan - 1)}`)
      }
      column += odfCount(tc.attributes["table:number-columns-repeated"])
    }
    row += odfCount(tr.attributes["table:number-rows-repeated"])
  }
  return out
})

/**
 * Reads all formula cells (`table:formula`) in a named sheet.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const formulas: {
  (sheet: string): (self: Workbook) => ReadonlyArray<FormulaEntry>
  (self: Workbook, sheet: string): ReadonlyArray<FormulaEntry>
} = dual(2, (self: Workbook, sheet: string): ReadonlyArray<FormulaEntry> => {
  const lower = Str.toLowerCase(sheet)
  const found = self.pipe(
    tableElements,
    Arr.filter((t) => Str.toLowerCase(t.attributes["table:name"] ?? "") === lower)
  )[0]
  if (found === undefined) {
    throw OfficeError.make({ reason: NotFound.make({ message: `There is no sheet "${sheet}"` }) })
  }
  const maxRepeatExpansion = 100_000
  let repeatBudget = maxRepeatExpansion
  const out: Array<FormulaEntry> = []
  let rowNum = 1
  for (const tr of tableRowElements(found)) {
    const rawRowRepeat = Option.getOrElse(Num.parse(tr.attributes["table:number-rows-repeated"] ?? "1"), () => 1)
    const rowRepeat = Number.isFinite(rawRowRepeat) ? Math.max(1, Math.trunc(rawRowRepeat)) : 1
    const rowFormulas: Array<{ readonly col: number; readonly formula: string }> = []
    let colNum = 1
    for (const tc of elements(tr)) {
      if (tc.name !== "table:table-cell" && tc.name !== "table:covered-table-cell") continue
      const rawColRepeat = Option.getOrElse(Num.parse(tc.attributes["table:number-columns-repeated"] ?? "1"), () => 1)
      const colRepeat = Number.isFinite(rawColRepeat) ? Math.max(1, Math.trunc(rawColRepeat)) : 1
      if (tc.name === "table:table-cell") {
        const f = tc.attributes["table:formula"]
        if (f !== undefined && f.length > 0) {
          const expr = stripOpenFormula(f)
          // Always preserve explicitly authored formula cells; enforce a sheet-wide repeat budget across columns and rows
          rowFormulas.push({ col: colNum, formula: expr })
          if (colRepeat > 1) {
            const extraCols = colRepeat - 1
            if (extraCols > repeatBudget) {
              throw OfficeError.make({
                reason: Unsupported.make({
                  message: `Sheet "${sheet}" exceeds the maximum repeated formula limit (${maxRepeatExpansion})`
                })
              })
            }
            repeatBudget -= extraCols
            for (let c = 1; c <= extraCols; c++) {
              rowFormulas.push({ col: colNum + c, formula: expr })
            }
          }
        }
      }
      colNum += colRepeat
    }
    if (rowFormulas.length > 0) {
      for (const entry of rowFormulas) {
        out.push({ row: rowNum, col: entry.col, formula: entry.formula })
      }
      if (rowRepeat > 1) {
        const extraRows = rowRepeat - 1
        if (extraRows > Math.floor(repeatBudget / rowFormulas.length)) {
          throw OfficeError.make({
            reason: Unsupported.make({
              message: `Sheet "${sheet}" exceeds the maximum repeated formula limit (${maxRepeatExpansion})`
            })
          })
        }
        repeatBudget -= extraRows * rowFormulas.length
        for (let r = 1; r <= extraRows; r++) {
          for (const entry of rowFormulas) {
            out.push({ row: rowNum + r, col: entry.col, formula: entry.formula })
          }
        }
      }
    }
    rowNum += rowRepeat
  }
  return out
})

const maxOdsColSpan = 1024
const maxOdsRowSpan = 100_000
const maxOdsCoveredCells = 500_000

const parseOdsSpan = (n: number | undefined, max: number): number => {
  if (n === undefined) return 1
  if (!Number.isFinite(n) || n > max) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Table span must be a finite number <= ${max}, got ${n}` })
    })
  }
  return Math.max(1, Math.trunc(n))
}

const computeOdsGridCols = (
  data: ReadonlyArray<ReadonlyArray<CellInput>>,
  isStyled: (v: CellInput) => v is StyledCell
): number => {
  const occupied = new Set<string>()
  let maxCols = 1
  let coveredCount = 0
  let authoredCells = 0
  for (let r = 0; r < data.length; r++) {
    const row = data[r]!
    authoredCells += row.length
    let c = 0
    for (const entry of row) {
      while (occupied.has(`${r},${c}`)) c++
      const rawCs = isStyled(entry) ? parseOdsSpan(entry.colSpan, maxOdsColSpan) : 1
      let cs = 1
      while (cs < rawCs && !occupied.has(`${r},${c + cs}`)) cs++
      const rs = isStyled(entry)
        ? Num.clamp(parseOdsSpan(entry.rowSpan, maxOdsRowSpan), { minimum: 1, maximum: data.length - r })
        : 1
      const addedCovered = rs * cs - 1
      if (addedCovered > maxOdsCoveredCells - coveredCount) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Table spans exceed the maximum covered cell limit (${maxOdsCoveredCells})`
          })
        })
      }
      coveredCount += addedCovered
      for (let dr = 0; dr < rs; dr++) {
        for (let dc = 0; dc < cs; dc++) {
          if (dr === 0 && dc === 0) continue
          occupied.add(`${r + dr},${c + dc}`)
        }
      }
      c += cs
      if (c > maxCols) maxCols = c
    }
  }
  if (data.length > 0 && maxCols > Math.floor((authoredCells + maxOdsCoveredCells) / data.length)) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message:
          `Sheet grid (${data.length} rows x ${maxCols} columns) exceeds the maximum implicit padding limit (${maxOdsCoveredCells} cells)`
      })
    })
  }
  return maxCols
}

/**
 * Adds a sheet populated with rows (values, formulas, or styled/spanning cells)
 * to an `.ods` workbook.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const addSheet: {
  (name: string, data: ReadonlyArray<ReadonlyArray<CellInput>>): (self: Workbook) => Workbook
  (self: Workbook, name: string, data: ReadonlyArray<ReadonlyArray<CellInput>>): Workbook
} = dual(3, (self: Workbook, name: string, data: ReadonlyArray<ReadonlyArray<CellInput>>): Workbook => {
  const lower = Str.toLowerCase(name)
  if (self.pipe(sheetNames, Arr.some((s) => Str.toLowerCase(s) === lower))) {
    throw OfficeError.make({ reason: Unsupported.make({ message: `There already is a sheet "${name}"` }) })
  }
  const isStyled = (v: CellInput): v is StyledCell => Predicate.isTagged(v, "StyledCell")
  const isFormula = (v: CellInput): v is Formula => Predicate.isTagged(v, "Formula")
  const cols = computeOdsGridCols(data, isStyled)
  let pkg = self.pkg
  const existingStyles = new Set(automaticStyleNames(pkg))
  const styleNames = new Map<string, string>()
  let nextStyleId = 1
  const covered = new Set<string>()
  const rowElements = Arr.map(data, (row, rIdx) => {
    const cells: Array<Xml.Element> = []
    let src = 0
    for (let c = 0; c < cols; c++) {
      const key = `${rIdx},${c}`
      if (covered.has(key)) {
        cells.push(el("table:covered-table-cell"))
        continue
      }
      if (src >= row.length) {
        let hasLaterCovered = false
        for (let k = c + 1; k < cols; k++) {
          if (covered.has(`${rIdx},${k}`)) {
            hasLaterCovered = true
            break
          }
        }
        if (!hasLaterCovered) break
        cells.push(el("table:table-cell"))
        continue
      }
      const entry = row[src++]!
      let value: CellValue = null
      let formulaStr: string | undefined
      let style: CellStyle | undefined
      let colSpan = 1
      let rowSpan = 1
      if (isStyled(entry)) {
        value = entry.value
        formulaStr = entry.formula
        style = entry.style
        const maxCs = Num.clamp(parseOdsSpan(entry.colSpan, maxOdsColSpan), { minimum: 1, maximum: cols - c })
        while (colSpan < maxCs && !covered.has(`${rIdx},${c + colSpan}`)) colSpan++
        rowSpan = Num.clamp(parseOdsSpan(entry.rowSpan, maxOdsRowSpan), { minimum: 1, maximum: data.length - rIdx })
      } else if (isFormula(entry)) {
        value = entry.value ?? null
        formulaStr = entry.formula
      } else {
        value = entry
      }
      for (let dr = 0; dr < rowSpan; dr++) {
        for (let dc = 0; dc < colSpan; dc++) {
          if (dr === 0 && dc === 0) continue
          covered.add(`${rIdx + dr},${c + dc}`)
        }
      }
      let styleName: string | undefined
      if (style !== undefined) {
        const sk = styleKey(style)
        styleName = styleNames.get(sk)
        if (styleName === undefined) {
          while (existingStyles.has(`ce_${nextStyleId}`)) nextStyleId++
          styleName = `ce_${nextStyleId++}`
          existingStyles.add(styleName)
          styleNames.set(sk, styleName)
          pkg = addAutomaticStyle(pkg, makeCellStyleElement(styleName, style))
        }
      }
      const attrs: { readonly [k: string]: string } = {
        ...(formulaStr !== undefined ? { "table:formula": formatOpenFormula(formulaStr) } : {}),
        ...(styleName !== undefined ? { "table:style-name": styleName } : {}),
        ...(colSpan > 1 ? { "table:number-columns-spanned": String(colSpan) } : {}),
        ...(rowSpan > 1 ? { "table:number-rows-spanned": String(rowSpan) } : {})
      }
      cells.push(makeCellElement(value, attrs))
    }
    return el("table:table-row", {}, cells)
  })
  const tableEl = el("table:table", { "table:name": name }, [
    el("table:table-column", { "table:number-columns-repeated": String(cols) }),
    ...rowElements
  ])
  return make(
    mapBody(
      pkg,
      "office:spreadsheet",
      (body) => ({
        ...body,
        children: [...body.children, tableEl]
      }),
      [tableEl]
    )
  )
})

const formatOdsSheetRef = (name: string): string =>
  /^[\p{L}\p{N}_]+$/u.test(name) ? name : `'${Str.replaceAll("'", "''")(name)}'`

const rewriteOdsAddressRef = (text: string, oldName: string, newName: string): string => {
  const oldLower = Str.toLowerCase(oldName)
  const replacement = formatOdsSheetRef(newName)
  const re = /(^|[: ;])(\$?)(?:'((?:[^']|'')+)'|([\p{L}\p{N}_]+))\./gu
  let out = ""
  let last = 0
  for (let m = re.exec(text); m !== null; m = re.exec(text)) {
    out += Str.slice(last, m.index)(text)
    const [whole, lead, dollar, quoted, bare] = m
    const candidate = quoted !== undefined ? Str.replaceAll("''", "'")(quoted) : (bare ?? "")
    out += Str.toLowerCase(candidate) === oldLower ? `${lead ?? ""}${dollar ?? ""}${replacement}.` : whole
    last = m.index + whole.length
  }
  return out + Str.slice(last)(text)
}

const rewriteOdsFormulaRefs = (formula: string, oldName: string, newName: string): string => {
  let out = ""
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]!
    if (ch === "\"") {
      let j = i + 1
      while (j < formula.length) {
        if (formula[j] === "\"") {
          if (formula[j + 1] === "\"") {
            j += 2
            continue
          }
          j++
          break
        }
        j++
      }
      out += Str.slice(i, j)(formula)
      i = j
      continue
    }
    if (ch === "[") {
      let j = i + 1
      let inSingle = false
      while (j < formula.length) {
        const c = formula[j]!
        if (c === "'") {
          if (inSingle && formula[j + 1] === "'") {
            j += 2
            continue
          }
          inSingle = !inSingle
        } else if (c === "]" && !inSingle) {
          break
        }
        j++
      }
      if (j < formula.length && formula[j] === "]") {
        const inner = Str.slice(i + 1, j)(formula)
        out += `[${rewriteOdsAddressRef(inner, oldName, newName)}]`
        i = j + 1
        continue
      }
    }
    out += ch
    i++
  }
  return out
}

const rewriteUnbracketedOdsRefs = (segment: string, oldName: string, newName: string): string => {
  const oldLower = Str.toLowerCase(oldName)
  const replacement = formatOdsSheetRef(newName)
  const re = /(^|[^'\p{L}\p{N}_])(\$?)(?:'((?:[^']|'')+)'|([\p{L}\p{N}_]+))\.(?=\$?[A-Za-z]+\$?\d+(?![\p{L}\p{N}_]))/gu
  let out = ""
  let last = 0
  for (let m = re.exec(segment); m !== null; m = re.exec(segment)) {
    out += Str.slice(last, m.index)(segment)
    const [whole, lead, dollar, quoted, bare] = m
    const candidate = quoted !== undefined ? Str.replaceAll("''", "'")(quoted) : (bare ?? "")
    out += Str.toLowerCase(candidate) === oldLower ? `${lead ?? ""}${dollar ?? ""}${replacement}.` : whole
    last = m.index + whole.length
  }
  return out + Str.slice(last)(segment)
}

const rewriteOdsConditionValue = (value: string, oldName: string, newName: string): string => {
  let out = ""
  let plainStart = 0
  let i = 0
  const flushPlain = (end: number): void => {
    if (end > plainStart) out += rewriteUnbracketedOdsRefs(Str.slice(plainStart, end)(value), oldName, newName)
  }
  while (i < value.length) {
    const ch = value[i]!
    if (ch === "'") {
      let j = i + 1
      while (j < value.length) {
        if (value[j] === "'") {
          if (value[j + 1] === "'") {
            j += 2
            continue
          }
          j++
          break
        }
        j++
      }
      i = j
      continue
    }
    if (ch === "\"") {
      flushPlain(i)
      let j = i + 1
      while (j < value.length) {
        if (value[j] === "\"") {
          if (value[j + 1] === "\"") {
            j += 2
            continue
          }
          j++
          break
        }
        j++
      }
      out += Str.slice(i, j)(value)
      i = j
      plainStart = i
      continue
    }
    if (ch === "[") {
      let j = i + 1
      let inSingle = false
      while (j < value.length) {
        const c = value[j]!
        if (c === "'") {
          if (inSingle && value[j + 1] === "'") {
            j += 2
            continue
          }
          inSingle = !inSingle
        } else if (c === "]" && !inSingle) {
          break
        }
        j++
      }
      if (j < value.length && value[j] === "]") {
        flushPlain(i)
        out += `[${rewriteOdsAddressRef(Str.slice(i + 1, j)(value), oldName, newName)}]`
        i = j + 1
        plainStart = i
        continue
      }
    }
    i++
  }
  flushPlain(value.length)
  return out
}

const rewriteOdsFormulasInElement = (elem: Xml.Element, oldName: string, newName: string): Xml.Element => {
  let nextAttrs = elem.attributes
  const formulaAttr = elem.attributes["table:formula"]
  if (formulaAttr !== undefined) {
    nextAttrs = { ...nextAttrs, "table:formula": rewriteOdsFormulaRefs(formulaAttr, oldName, newName) }
  }
  if (elem.name === "table:table") {
    const printRanges = elem.attributes["table:print-ranges"]
    if (printRanges !== undefined) {
      nextAttrs = { ...nextAttrs, "table:print-ranges": rewriteOdsAddressRef(printRanges, oldName, newName) }
    }
  } else if (elem.name === "table:named-range") {
    const rangeAttr = elem.attributes["table:cell-range-address"]
    const baseAttr = elem.attributes["table:base-cell-address"]
    if (rangeAttr !== undefined || baseAttr !== undefined) {
      nextAttrs = {
        ...nextAttrs,
        ...(rangeAttr === undefined
          ? {}
          : { "table:cell-range-address": rewriteOdsAddressRef(rangeAttr, oldName, newName) }),
        ...(baseAttr === undefined
          ? {}
          : { "table:base-cell-address": rewriteOdsAddressRef(baseAttr, oldName, newName) })
      }
    }
  } else if (elem.name === "table:named-expression") {
    const exprAttr = elem.attributes["table:expression"]
    const baseAttr = elem.attributes["table:base-cell-address"]
    if (exprAttr !== undefined || baseAttr !== undefined) {
      nextAttrs = {
        ...nextAttrs,
        ...(exprAttr === undefined
          ? {}
          : { "table:expression": rewriteOdsFormulaRefs(exprAttr, oldName, newName) }),
        ...(baseAttr === undefined
          ? {}
          : { "table:base-cell-address": rewriteOdsAddressRef(baseAttr, oldName, newName) })
      }
    }
  } else if (elem.name === "table:content-validation") {
    const condAttr = elem.attributes["table:condition"]
    const baseAttr = elem.attributes["table:base-cell-address"]
    if (condAttr !== undefined || baseAttr !== undefined) {
      nextAttrs = {
        ...nextAttrs,
        ...(condAttr === undefined
          ? {}
          : { "table:condition": rewriteOdsConditionValue(condAttr, oldName, newName) }),
        ...(baseAttr === undefined
          ? {}
          : { "table:base-cell-address": rewriteOdsAddressRef(baseAttr, oldName, newName) })
      }
    }
  } else if (elem.name === "table:database-range") {
    const targetAttr = elem.attributes["table:target-range-address"]
    if (targetAttr !== undefined) {
      nextAttrs = { ...nextAttrs, "table:target-range-address": rewriteOdsAddressRef(targetAttr, oldName, newName) }
    }
  } else if (elem.name === "calcext:conditional-format") {
    const targetAttr = elem.attributes["calcext:target-range-address"]
    if (targetAttr !== undefined) {
      nextAttrs = {
        ...nextAttrs,
        "calcext:target-range-address": rewriteOdsAddressRef(targetAttr, oldName, newName)
      }
    }
  } else if (elem.name === "calcext:condition") {
    const valAttr = elem.attributes["calcext:value"]
    const baseAttr = elem.attributes["calcext:base-cell-address"]
    if (valAttr !== undefined || baseAttr !== undefined) {
      nextAttrs = {
        ...nextAttrs,
        ...(valAttr === undefined
          ? {}
          : { "calcext:value": rewriteOdsConditionValue(valAttr, oldName, newName) }),
        ...(baseAttr === undefined
          ? {}
          : { "calcext:base-cell-address": rewriteOdsAddressRef(baseAttr, oldName, newName) })
      }
    }
  }
  const nextChildren = Arr.map(
    elem.children,
    (c) => typeof c === "string" ? c : rewriteOdsFormulasInElement(c, oldName, newName)
  )
  return el(elem.name, nextAttrs, nextChildren)
}

/**
 * Renames a sheet in the workbook and updates formula and named-range sheet references.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const renameSheet: {
  (oldName: string, newName: string): (self: Workbook) => Workbook
  (self: Workbook, oldName: string, newName: string): Workbook
} = dual(3, (self: Workbook, oldName: string, newName: string): Workbook => {
  const oldLower = Str.toLowerCase(oldName)
  const newLower = Str.toLowerCase(newName)
  const existing = sheetNames(self)
  if (!Arr.some(existing, (s) => Str.toLowerCase(s) === oldLower)) {
    throw OfficeError.make({ reason: NotFound.make({ message: `There is no sheet "${oldName}"` }) })
  }
  if (oldLower !== newLower && Arr.some(existing, (s) => Str.toLowerCase(s) === newLower)) {
    throw OfficeError.make({ reason: Unsupported.make({ message: `There already is a sheet "${newName}"` }) })
  }
  return make(
    mapBody(self.pkg, "office:spreadsheet", (body) =>
      withChildren(
        body,
        Arr.map(body.children, (node) => {
          if (typeof node === "string") return node
          if (node.name === "table:table") {
            const renamed = Str.toLowerCase(node.attributes["table:name"] ?? "") === oldLower
              ? el("table:table", { ...node.attributes, "table:name": newName }, node.children)
              : node
            return rewriteOdsFormulasInElement(renamed, oldName, newName)
          }
          return rewriteOdsFormulasInElement(node, oldName, newName)
        })
      ))
  )
})

/**
 * Sets column widths (in centimeters) on a named sheet.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setColumnWidths: {
  (sheet: string, widthsCm: ReadonlyArray<number>): (self: Workbook) => Workbook
  (self: Workbook, sheet: string, widthsCm: ReadonlyArray<number>): Workbook
} = dual(3, (self: Workbook, sheet: string, widthsCm: ReadonlyArray<number>): Workbook => {
  const lower = Str.toLowerCase(sheet)
  const names = sheetNames(self)
  const sheetIdx = Arr.findFirstIndex(names, (s) => Str.toLowerCase(s) === lower)
  if (Option.isNone(sheetIdx)) {
    throw OfficeError.make({ reason: NotFound.make({ message: `There is no sheet "${sheet}"` }) })
  }
  if (widthsCm.length === 0) return self
  let pkg = self.pkg
  const styleNames = Arr.map(widthsCm, (w) => {
    if (!Number.isFinite(w) || w <= 0 || w > 10000) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: `Column width must be between 0.01 and 10000 cm, got ${w}` })
      })
    }
    const rounded = w.toFixed(2)
    if (Number(rounded) <= 0) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: `Column width must round to at least 0.01 cm, got ${w}` })
      })
    }
    const preferred = `co_w${Str.replaceAll(".", "_")(rounded)}`
    const [nextPkg, styleName] = ensureAutomaticStyle(pkg, preferred, "table-column", [
      el("style:table-column-properties", { "style:column-width": `${rounded}cm` })
    ])
    pkg = nextPkg
    return styleName
  })
  return make(
    mapBody(pkg, "office:spreadsheet", (body) =>
      withChildren(
        body,
        Arr.map(body.children, (node) => {
          if (
            typeof node === "string" || node.name !== "table:table" ||
            Str.toLowerCase(node.attributes["table:name"] ?? "") !== lower
          ) {
            return node
          }
          let colCursor = 0
          const rewriteColChildren = (
            kids: ReadonlyArray<string | Xml.Element>
          ): ReadonlyArray<string | Xml.Element> =>
            Arr.flatMap(kids, (c): ReadonlyArray<string | Xml.Element> => {
              if (typeof c === "string") return [c]
              if (c.name === "table:table-column") {
                const rawRep = Option.getOrElse(
                  Num.parse(c.attributes["table:number-columns-repeated"] ?? "1"),
                  () => 1
                )
                const rep = Number.isFinite(rawRep) ? Math.max(1, Math.trunc(rawRep)) : 1
                if (colCursor >= styleNames.length) {
                  colCursor += rep
                  return [c]
                }
                const overlapEnd = Math.min(colCursor + rep, styleNames.length)
                const baseAttrs = Record.filter(c.attributes, (_v, k) => k !== "table:number-columns-repeated")
                const outCols: Array<Xml.Element> = []
                for (let idx = colCursor; idx < overlapEnd; idx++) {
                  outCols.push(
                    el("table:table-column", { ...baseAttrs, "table:style-name": styleNames[idx]! }, c.children)
                  )
                }
                const remaining = colCursor + rep - overlapEnd
                if (remaining > 0) {
                  outCols.push(
                    el(
                      "table:table-column",
                      remaining === 1
                        ? baseAttrs
                        : { ...baseAttrs, "table:number-columns-repeated": String(remaining) },
                      c.children
                    )
                  )
                }
                colCursor += rep
                return outCols
              }
              if (colContainerTags.has(c.name)) {
                return [withChildren(c, rewriteColChildren(c.children))]
              }
              return [c]
            })
          const rewritten = rewriteColChildren(node.children)
          if (colCursor >= styleNames.length) {
            return withChildren(node, rewritten)
          }
          const extraCols: Array<Xml.Element> = []
          for (let idx = colCursor; idx < styleNames.length; idx++) {
            extraCols.push(el("table:table-column", { "table:style-name": styleNames[idx]! }))
          }
          let lastColIdx = -1
          let afterPreIdx = 0
          for (let i = 0; i < rewritten.length; i++) {
            const c = rewritten[i]!
            if (typeof c === "string") continue
            if (c.name === "table:table-column" || colContainerTags.has(c.name)) {
              lastColIdx = i
            } else if (lastColIdx === -1 && preColumnTags.has(c.name)) {
              afterPreIdx = i + 1
            }
          }
          const insertAt = lastColIdx >= 0 ? lastColIdx + 1 : afterPreIdx
          return withChildren(node, [
            ...rewritten.slice(0, insertAt),
            ...extraCols,
            ...rewritten.slice(insertAt)
          ])
        })
      ))
  )
})

/**
 * Lists all workbook-level named ranges (`table:named-range`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const namedRanges = (wb: Workbook): ReadonlyArray<NamedRange> => {
  const exprs = child(getBody(wb.pkg, "office:spreadsheet"), "table:named-expressions")
  if (exprs === undefined) return []
  return Arr.map(childrenNamed(exprs, "table:named-range"), (nr): NamedRange => ({
    name: nr.attributes["table:name"] ?? "",
    range: nr.attributes["table:cell-range-address"] ?? "",
    ...(nr.attributes["table:base-cell-address"] !== undefined
      ? { baseCell: nr.attributes["table:base-cell-address"] }
      : {})
  }))
}

/**
 * Defines or replaces a workbook-level named range (`table:named-range`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const defineName: {
  (name: string, range: string, baseCell?: string): (self: Workbook) => Workbook
  (self: Workbook, name: string, range: string, baseCell?: string): Workbook
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Workbook, name: string, range: string, baseCell?: string): Workbook => {
    const defaultSheet = formatOdsSheetRef(sheetNames(self)[0] ?? "Sheet1")
    const nrEl = el("table:named-range", {
      "table:name": name,
      "table:cell-range-address": range,
      "table:base-cell-address": baseCell ?? `$${defaultSheet}.$A$1`
    })
    return make(
      mapBody(self.pkg, "office:spreadsheet", (body) => {
        const existing = child(body, "table:named-expressions")
        if (existing === undefined) {
          return withChildren(body, [...body.children, el("table:named-expressions", {}, [nrEl])])
        }
        const filtered = Arr.filter(
          existing.children,
          (c) => typeof c === "string" || c.name !== "table:named-range" || c.attributes["table:name"] !== name
        )
        return withChildren(
          body,
          Arr.map(body.children, (node) =>
            typeof node !== "string" && node.name === "table:named-expressions"
              ? withChildren(node, [...filtered, nrEl])
              : node)
        )
      })
    )
  }
)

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
      const name = headerSlotName(headerRow[c]!)
      if (name !== undefined) names.set(c, name)
    }
    const decodeRow = Schema.decodeUnknownEffect(schema, { errors: "all" })
    const out: Array<S["Type"]> = []
    for (let r = headerIndex + 1; r < grid.length; r++) {
      const row = grid[r]!
      const record: { [column: string]: CellValue } = {}
      for (const [col, name] of names) {
        const val = row[col]
        if (val !== undefined && val !== null) {
          Object.defineProperty(record, name, { value: val, enumerable: true, writable: true, configurable: true })
        }
      }
      if (Record.keys(record).length === 0) continue
      const decoded = yield* decodeRow(record)
      out.push(decoded)
    }
    return out
  })
)

const parseOdfRepeat = (raw: string | undefined): number => {
  const parsed = Option.getOrElse(Num.parse(raw ?? "1"), () => 1)
  return Number.isFinite(parsed) ? Math.max(1, Math.trunc(parsed)) : 1
}

const headerSlotName = (value: CellValue): string | undefined =>
  typeof value === "string" && Str.trim(value).length > 0 ? value : undefined

const isEmptyOdfRow = (
  tr: Xml.Element,
  budget: OdfExpansionBudget,
  cache: WeakMap<Xml.Element, boolean>
): boolean => {
  const cached = cache.get(tr)
  if (cached !== undefined) return cached
  let empty = true
  for (const tc of elements(tr)) {
    if (tc.name === "table:covered-table-cell") {
      empty = false
      break
    }
    if (tc.name !== "table:table-cell") continue
    const formula = tc.attributes["table:formula"]
    if (formula !== undefined && formula.length > 0) {
      empty = false
      break
    }
    if (descendants(tc, "office:annotation").length > 0) {
      empty = false
      break
    }
    if (readCell(tc, budget) !== null) {
      empty = false
      break
    }
  }
  cache.set(tr, empty)
  return empty
}

const hasPopulatedRow = (
  node: string | Xml.Element,
  budget: OdfExpansionBudget,
  cache: WeakMap<Xml.Element, boolean>
): boolean => {
  if (typeof node === "string") return false
  if (node.name === "table:table-row") return !isEmptyOdfRow(node, budget, cache)
  if (rowContainerTags.has(node.name)) {
    return Arr.some(tableRowElements(node), (tr) => !isEmptyOdfRow(tr, budget, cache))
  }
  return false
}

const consumeLeadingEmptyRows = (
  nodes: ReadonlyArray<string | Xml.Element>,
  toConsume: number,
  budget: OdfExpansionBudget,
  cache: WeakMap<Xml.Element, boolean>
): readonly [ReadonlyArray<string | Xml.Element>, number] => {
  if (toConsume <= 0) return [nodes, 0] as const
  let remaining = toConsume
  const out: Array<string | Xml.Element> = []
  for (const node of nodes) {
    if (remaining <= 0 || typeof node === "string") {
      out.push(node)
      continue
    }
    if (node.name === "table:table-row" && isEmptyOdfRow(node, budget, cache)) {
      const rep = parseOdfRepeat(node.attributes["table:number-rows-repeated"])
      if (rep <= remaining) {
        remaining -= rep
      } else {
        const nextRep = rep - remaining
        const baseAttrs = Record.filter(node.attributes, (_v, k) => k !== "table:number-rows-repeated")
        out.push(
          el(
            "table:table-row",
            nextRep === 1 ? baseAttrs : { ...baseAttrs, "table:number-rows-repeated": String(nextRep) },
            node.children
          )
        )
        remaining = 0
      }
      continue
    }
    if (rowContainerTags.has(node.name) && !hasPopulatedRow(node, budget, cache)) {
      const [nextKids, nextRemaining] = consumeLeadingEmptyRows(node.children, remaining, budget, cache)
      remaining = nextRemaining
      if (Arr.some(nextKids, (c) => typeof c !== "string")) {
        out.push(withChildren(node, nextKids))
      }
      continue
    }
    out.push(node)
  }
  return [out, remaining] as const
}

const insertRowsIntoChildren = (
  children: ReadonlyArray<string | Xml.Element>,
  newRows: ReadonlyArray<Xml.Element>,
  budget: OdfExpansionBudget,
  cache: WeakMap<Xml.Element, boolean>
): readonly [ReadonlyArray<string | Xml.Element>, number] => {
  let lastPopulatedIdx = -1
  for (let i = children.length - 1; i >= 0; i--) {
    if (hasPopulatedRow(children[i]!, budget, cache)) {
      lastPopulatedIdx = i
      break
    }
  }
  if (lastPopulatedIdx === -1) {
    const firstRowIdx = Arr.findFirstIndex(
      children,
      (c) => typeof c !== "string" && (c.name === "table:table-row" || rowContainerTags.has(c.name))
    )
    const insertAt = Option.getOrElse(firstRowIdx, () => children.length)
    const [tail, remaining] = consumeLeadingEmptyRows(children.slice(insertAt), newRows.length, budget, cache)
    return [[...children.slice(0, insertAt), ...newRows, ...tail], remaining] as const
  }
  const lastPopulated = children[lastPopulatedIdx]! as Xml.Element
  if (
    lastPopulated.name !== "table:table-row" &&
    lastPopulated.name !== "table:table-header-rows" &&
    rowContainerTags.has(lastPopulated.name)
  ) {
    const [updatedKids, remaining] = insertRowsIntoChildren(lastPopulated.children, newRows, budget, cache)
    const [tail, finalRemaining] = consumeLeadingEmptyRows(
      children.slice(lastPopulatedIdx + 1),
      remaining,
      budget,
      cache
    )
    return [
      [...children.slice(0, lastPopulatedIdx), withChildren(lastPopulated, updatedKids), ...tail],
      finalRemaining
    ] as const
  }
  const [tail, remaining] = consumeLeadingEmptyRows(children.slice(lastPopulatedIdx + 1), newRows.length, budget, cache)
  return [[...children.slice(0, lastPopulatedIdx + 1), ...newRows, ...tail], remaining] as const
}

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
    const headerSlots: ReadonlyArray<string | undefined> = Option.isSome(headerRow)
      ? Arr.map(headerRow.value, headerSlotName)
      : fields
    const columns = Arr.filter(headerSlots, (name): name is string => name !== undefined)
    const missing = Arr.filter(fields, (f) => !Arr.contains(columns, f))
    if (Arr.isReadonlyArrayNonEmpty(missing)) {
      const message = `${sheet} has no column named ${Arr.join(missing, " or ")}`
      return yield* OfficeError.make({ reason: NotFound.make({ message }) })
    }
    const namedSlots: Array<readonly [number, string]> = []
    for (let i = 0; i < headerSlots.length; i++) {
      const name = headerSlots[i]
      if (name !== undefined) namedSlots.push([i, name] as const)
    }
    const buildSparseRowEl = (rec: { readonly [k: string]: CellValue | undefined }): Xml.Element => {
      const cells: Array<Xml.Element> = []
      let cursor = 0
      for (const [colIdx, colName] of namedSlots) {
        if (!Record.has(rec, colName)) continue
        const val = rec[colName]
        if (val === undefined || val === null) continue
        const gap = colIdx - cursor
        if (gap > 0) {
          cells.push(
            el("table:table-cell", gap === 1 ? {} : { "table:number-columns-repeated": String(gap) })
          )
        }
        cells.push(makeCellElement(val))
        cursor = colIdx + 1
      }
      return el("table:table-row", {}, cells.length > 0 ? cells : [el("table:table-cell")])
    }
    const newRowEls: Array<Xml.Element> = [
      ...(Option.isSome(headerRow)
        ? []
        : [el("table:table-row", {}, Arr.map(columns, (col) => makeCellElement(col)))]),
      ...Arr.map(encodedRows, buildSparseRowEl)
    ]
    const lower = Str.toLowerCase(sheet)
    const budget = makeOdfBudget()
    const rowEmptyCache = new WeakMap<Xml.Element, boolean>()
    return yield* Effect.try({
      try: () =>
        make(
          mapBody(
            self.pkg,
            "office:spreadsheet",
            (body) => ({
              ...body,
              children: Arr.map(body.children, (node) =>
                typeof node !== "string" &&
                  node.name === "table:table" &&
                  Str.toLowerCase(node.attributes["table:name"] ?? "") === lower
                  ? withChildren(node, insertRowsIntoChildren(node.children, newRowEls, budget, rowEmptyCache)[0])
                  : node)
            }),
            newRowEls
          )
        ),
      catch: (cause) =>
        isOfficeError(cause) ? cause : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
    })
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
    const grid = Arr.map(data, (row) => Arr.map(row, formatCsvCell))
    return yield* encodeCsvGrid(grid, options)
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
    const parsed = yield* decodeCsvGrid(csv, options)
    const parseNumbers = options?.parseNumbers ?? true
    return yield* Effect.try({
      try: () => addSheet(self, name, Arr.map(parsed, (row) => Arr.map(row, (v) => parseCsvCell(v, parseNumbers)))),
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

/**
 * A worksheet whose rows are produced lazily by an Effect `Stream` for
 * constant-memory `.ods` generation via {@link encodeStream}.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface StreamSheet<E = never, R = never> {
  readonly name: string
  readonly rows: Stream.Stream<ReadonlyArray<CellValue | Formula>, E, R>
  readonly columnWidths?: ReadonlyArray<number> | undefined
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
}

const escapeOdsXmlAttr = (text: string): string =>
  pipe(
    sanitizeXml10(text),
    Str.replaceAll("&", "&amp;"),
    Str.replaceAll("<", "&lt;"),
    Str.replaceAll(">", "&gt;"),
    Str.replaceAll("\"", "&quot;"),
    Str.replaceAll("'", "&apos;"),
    Str.replaceAll("\r", "&#13;"),
    Str.replaceAll("\n", "&#10;"),
    Str.replaceAll("\t", "&#9;")
  )

/** Encodes ODF §6.1.2 paragraph text with `<text:s>`, `<text:tab/>`, `<text:line-break/>`, and `&#13;`. */
const formatOdsTextRuns = (text: string): string => {
  const clean = sanitizeXml10(text)
  let out = ""
  let i = 0
  while (i < clean.length) {
    const ch = clean[i]!
    if (ch === "\n") {
      out += "<text:line-break/>"
      i++
    } else if (ch === "\t") {
      out += "<text:tab/>"
      i++
    } else if (ch === "\r") {
      out += "&#13;"
      i++
    } else if (ch === "&") {
      out += "&amp;"
      i++
    } else if (ch === "<") {
      out += "&lt;"
      i++
    } else if (ch === ">") {
      out += "&gt;"
      i++
    } else if (ch === " ") {
      let j = i
      while (j < clean.length && clean[j] === " ") j++
      const run = j - i
      const atStart = i === 0
      const atEnd = j === clean.length
      if (atStart) {
        out += run === 1 ? "<text:s/>" : `<text:s text:c="${run}"/>`
      } else if (run === 1) {
        out += atEnd ? "<text:s/>" : " "
      } else {
        out += run === 2 ? " <text:s/>" : ` <text:s text:c="${run - 1}"/>`
      }
      i = j
    } else {
      out += ch
      i++
    }
  }
  return out
}

const serializeOdsStreamRow = (
  row: ReadonlyArray<CellValue | Formula>,
  headerStyleName: string | undefined
): Effect.Effect<string, OfficeError> => {
  const styleAttr = headerStyleName === undefined ? "" : ` table:style-name="${escapeOdsXmlAttr(headerStyleName)}"`
  let cellsXml = ""
  for (let i = 0; i < row.length; i++) {
    const entry = row[i]!
    const isFormula = Predicate.isTagged(entry, "Formula")
    const val: CellValue = isFormula ? (entry.value ?? null) : entry
    const fAttr = isFormula ? ` table:formula="${escapeOdsXmlAttr(formatOpenFormula(entry.formula))}"` : ""
    if (val === null) {
      cellsXml += `<table:table-cell${styleAttr}${fAttr}/>`
    } else if (typeof val === "number") {
      if (!Number.isFinite(val)) {
        return Effect.fail(
          OfficeError.make({
            reason: Unsupported.make({ message: `Streamed ODS cell cannot hold non-finite number ${val}` })
          })
        )
      }
      cellsXml +=
        `<table:table-cell office:value-type="float" office:value="${val}"${styleAttr}${fAttr}><text:p>${val}</text:p></table:table-cell>`
    } else if (typeof val === "boolean") {
      const boolAttr = val ? "true" : "false"
      const boolText = val ? "TRUE" : "FALSE"
      cellsXml +=
        `<table:table-cell office:value-type="boolean" office:boolean-value="${boolAttr}"${styleAttr}${fAttr}><text:p>${boolText}</text:p></table:table-cell>`
    } else {
      const escaped = formatOdsTextRuns(val)
      cellsXml +=
        `<table:table-cell office:value-type="string"${styleAttr}${fAttr}><text:p>${escaped}</text:p></table:table-cell>`
    }
  }
  return Effect.succeed(
    cellsXml.length === 0
      ? "<table:table-row><table:table-cell/></table:table-row>"
      : `<table:table-row>${cellsXml}</table:table-row>`
  )
}

const streamOdsContentXml = <E, R>(
  headerXml: string,
  footerXml: string,
  sheetSpecs: ReadonlyArray<{
    readonly name: string
    readonly spec: StreamSheet<E, R>
    readonly colStyleNames: ReadonlyArray<string>
    readonly headerStyleName: string | undefined
  }>
): Stream.Stream<Uint8Array, OfficeError | E, R> =>
  Stream.suspend(() => {
    const flushThreshold = 65_536
    let buf = headerXml
    const sheetsStream = Stream.fromIterable(sheetSpecs).pipe(
      Stream.flatMap(
        ({ colStyleNames, headerStyleName, name, spec }): Stream.Stream<Uint8Array, OfficeError | E, R> =>
          Stream.suspend(() => {
            let rowIdx = 0
            const colsXml = colStyleNames.length === 0
              ? "<table:table-column/>"
              : Arr.join(
                Arr.map(colStyleNames, (sn) => `<table:table-column table:style-name="${escapeOdsXmlAttr(sn)}"/>`),
                ""
              )
            buf += `<table:table table:name="${escapeOdsXmlAttr(name)}">${colsXml}`
            const body = spec.rows.pipe(
              Stream.mapEffect((row): Effect.Effect<Uint8Array | undefined, OfficeError> => {
                rowIdx++
                return Effect.map(
                  serializeOdsStreamRow(row, rowIdx === 1 ? headerStyleName : undefined),
                  (rowXml) => {
                    buf += rowXml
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
            const closeTable = Stream.fromEffect(
              Effect.sync(() => {
                // ODF 1.2 schema requires at least one table-row inside every table:table
                if (rowIdx === 0) buf += "<table:table-row><table:table-cell/></table:table-row>"
                buf += "</table:table>"
                if (buf.length >= flushThreshold) {
                  const chunk = utf8Encode(buf)
                  buf = ""
                  return chunk
                }
                return undefined
              })
            ).pipe(Stream.filter((chunk): chunk is Uint8Array => chunk !== undefined))
            return Stream.concat(body, closeTable)
          }),
        { concurrency: 1 }
      )
    )
    const tail = Stream.fromEffect(
      Effect.sync(() => {
        const chunk = utf8Encode(`${buf}${footerXml}`)
        buf = ""
        return chunk
      })
    )
    return Stream.concat(sheetsStream, tail)
  })

/**
 * Streams one or more worksheets directly into `.ods` bytes with O(1) row
 * memory using Effect's streaming `Zip.encode()` channel.
 *
 * **Details**
 *
 * Emits the uncompressed `mimetype` entry first per the OpenDocument 1.2
 * specification, followed by manifest/meta/styles parts and a lazily streamed
 * `content.xml` serialized in ~64 KiB XML chunks.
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
          reason: Unsupported.make({ message: "An ODS workbook needs at least one sheet" })
        })
      }
      const skeleton = yield* Effect.try({
        try: () => {
          let pkg = options?.metadata === undefined ? empty.pkg : writeOdfMetadata(empty.pkg, options.metadata)
          const seenNames = new Set<string>()
          const existingStyles = new Set(automaticStyleNames(pkg))
          let nextCellStyleId = 1
          const sheetSpecs: Array<{
            readonly name: string
            readonly spec: StreamSheet<E, R>
            readonly colStyleNames: ReadonlyArray<string>
            readonly headerStyleName: string | undefined
          }> = []
          for (const spec of sheets) {
            const sanitizedName = sanitizeXml10(spec.name)
            if (sanitizedName.length === 0) {
              throw OfficeError.make({
                reason: Unsupported.make({ message: "Sheet name cannot be empty" })
              })
            }
            const lower = Str.toLowerCase(sanitizedName)
            if (seenNames.has(lower)) {
              throw OfficeError.make({
                reason: Unsupported.make({ message: `There already is a sheet "${sanitizedName}"` })
              })
            }
            seenNames.add(lower)
            const colStyleNames: Array<string> = []
            if (spec.columnWidths !== undefined) {
              for (const w of spec.columnWidths) {
                if (!Number.isFinite(w) || w <= 0 || w > 10000) {
                  throw OfficeError.make({
                    reason: Unsupported.make({ message: `Column width must be between 0.01 and 10000 cm, got ${w}` })
                  })
                }
                const rounded = w.toFixed(2)
                if (Number(rounded) <= 0) {
                  throw OfficeError.make({
                    reason: Unsupported.make({ message: `Column width must round to at least 0.01 cm, got ${w}` })
                  })
                }
                const preferred = `co_w${Str.replaceAll(".", "_")(rounded)}`
                const [nextPkg, styleName] = ensureAutomaticStyle(pkg, preferred, "table-column", [
                  el("style:table-column-properties", { "style:column-width": `${rounded}cm` })
                ])
                pkg = nextPkg
                colStyleNames.push(styleName)
              }
            }
            let headerStyleName: string | undefined = undefined
            if (spec.headerStyle !== undefined) {
              let candidate = `ce_h${nextCellStyleId++}`
              while (existingStyles.has(candidate)) candidate = `ce_h${nextCellStyleId++}`
              existingStyles.add(candidate)
              pkg = addAutomaticStyle(pkg, makeCellStyleElement(candidate, spec.headerStyle))
              headerStyleName = candidate
            }
            sheetSpecs.push({ name: sanitizedName, spec, colStyleNames, headerStyleName })
          }
          return { pkg, sheetSpecs }
        },
        catch: (err) =>
          isOfficeError(err)
            ? err
            : OfficeError.make({ reason: Unsupported.make({ message: String(err) }) })
      })

      // ODF 1.2 Part 3 §3.3 requires zero local-header extra bytes on `mimetype`
      // so the payload starts at byte offset 38; mtime > 2038 omits Zip's UT extra field.
      const odfMimetypeMtime = DateTime.toDateUtc(DateTime.makeUnsafe("2040-01-01T00:00:00Z"))
      const entries: Array<Zip.ContentEntry | Zip.Entry<OfficeError | E, R>> = [
        Zip.file("mimetype", utf8Encode(mimeType), { method: "Store", mtime: odfMimetypeMtime })
      ]
      let contentXmlHeader = ""
      let contentXmlFooter = ""
      for (const [partPath, part] of skeleton.pkg.parts) {
        if (partPath === "mimetype") continue
        if (partPath === "content.xml" && part.xml !== undefined) {
          const rendered = yield* print("content.xml", part.xml)
          const openTag = "<office:spreadsheet>"
          const emptyPair = "<office:spreadsheet></office:spreadsheet>"
          const selfClosing = "<office:spreadsheet/>"
          if (Str.includes(emptyPair)(rendered)) {
            const idx = Option.getOrElse(Str.indexOf(emptyPair)(rendered), () => 0)
            contentXmlHeader = `${Str.slice(0, idx)(rendered)}${openTag}`
            contentXmlFooter = `</office:spreadsheet>${Str.slice(idx + emptyPair.length)(rendered)}`
          } else {
            const idx = Option.getOrElse(Str.indexOf(selfClosing)(rendered), () => 0)
            contentXmlHeader = `${Str.slice(0, idx)(rendered)}${openTag}`
            contentXmlFooter = `</office:spreadsheet>${Str.slice(idx + selfClosing.length)(rendered)}`
          }
        } else if (part.xml !== undefined) {
          const text = yield* print(partPath, part.xml)
          entries.push(Zip.file(partPath, utf8Encode(text)))
        } else if (part.bytes !== undefined) {
          entries.push(Zip.file(partPath, part.bytes))
        }
      }
      entries.push(
        Zip.fileStream("content.xml", streamOdsContentXml(contentXmlHeader, contentXmlFooter, skeleton.sheetSpecs))
      )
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

const isUint8Array = (input: unknown): input is Uint8Array => input instanceof Uint8Array

const maxOdsMimetypeBytes = 256
const maxOdsStreamRowNodes = 65_536
const maxOdsStreamRowCols = 65_536
const maxOdsStreamRowChars = 4_000_000

const odsAttrsCharSize = (attrs: Readonly<Record<string, string>>): number => {
  let total = 0
  for (const [k, v] of Record.toEntries(attrs)) {
    total += k.length + v.length + 4
  }
  return total
}

const parseOdsRowElement = (
  tr: Xml.Element,
  sheetLabel: string,
  budget: OdfExpansionBudget,
  maxExpandedRows: number,
  maxExpandedCells: number,
  pendingEmptyRowsRef: { count: number; repeated: number }
): ReadonlyArray<ReadonlyArray<CellValue>> => {
  const emptyRow: ReadonlyArray<CellValue> = []
  const rawRowRepeat = Option.getOrElse(Num.parse(tr.attributes["table:number-rows-repeated"] ?? "1"), () => 1)
  const rowRepeat = Number.isFinite(rawRowRepeat) ? Math.max(1, Math.trunc(rawRowRepeat)) : 1
  const cells: Array<CellValue> = []
  let pendingEmptyCols = 0
  let pendingRepeatedEmptyCols = 0
  let rowChars = 0
  for (const tc of elements(tr)) {
    if (tc.name !== "table:table-cell" && tc.name !== "table:covered-table-cell") continue
    const rawColRepeat = Option.getOrElse(Num.parse(tc.attributes["table:number-columns-repeated"] ?? "1"), () => 1)
    const colRepeat = Number.isFinite(rawColRepeat) ? Math.max(1, Math.trunc(rawColRepeat)) : 1
    const cellTextCap = Num.clamp(maxOdsStreamRowChars - rowChars, { minimum: 0, maximum: budget.chars })
    const cellTextBudget: OdfExpansionBudget = { rows: 1, cells: maxOdsStreamRowCols, chars: cellTextCap }
    const val = tc.name === "table:covered-table-cell" ? null : readCell(tc, cellTextBudget)
    budget.chars -= cellTextCap - cellTextBudget.chars
    if (val === null) {
      pendingEmptyCols = Math.min(pendingEmptyCols + colRepeat, maxOdsStreamRowCols + 1)
      pendingRepeatedEmptyCols = Math.min(pendingRepeatedEmptyCols + (colRepeat - 1), maxExpandedCells + 1)
      continue
    }
    if (cells.length + pendingEmptyCols + colRepeat > maxOdsStreamRowCols) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `Sheet "${sheetLabel}" row exceeds maximum streaming column count (${maxOdsStreamRowCols})`
        })
      })
    }
    // Only charge synthetic repeated copies (`colRepeat - 1`) to the sheet-wide repeat budget
    const extraRepeatedColCells = pendingRepeatedEmptyCols + (colRepeat - 1)
    if (extraRepeatedColCells > budget.cells) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `Sheet "${sheetLabel}" exceeds the maximum expanded cell limit (${maxExpandedCells})`
        })
      })
    }
    const stride = cellTextLen(val)
    const addedRowChars = pendingEmptyCols + colRepeat * stride
    if (rowChars + addedRowChars > maxOdsStreamRowChars) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `Sheet "${sheetLabel}" row exceeds maximum streaming text size (${maxOdsStreamRowChars} chars)`
        })
      })
    }
    if (colRepeat > 1 && colRepeat - 1 > Math.floor((budget.chars - pendingRepeatedEmptyCols) / stride)) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: `Sheet "${sheetLabel}" exceeds the maximum expanded text limit` })
      })
    }
    if (pendingRepeatedEmptyCols > budget.chars) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: `Sheet "${sheetLabel}" exceeds the maximum expanded text limit` })
      })
    }
    budget.cells -= extraRepeatedColCells
    budget.chars -= pendingRepeatedEmptyCols + (colRepeat - 1) * stride
    rowChars += addedRowChars
    for (let i = 0; i < pendingEmptyCols; i++) cells.push(null)
    pendingEmptyCols = 0
    pendingRepeatedEmptyCols = 0
    for (let i = 0; i < colRepeat; i++) cells.push(val)
  }
  if (cells.length === 0) {
    pendingEmptyRowsRef.count = Math.min(pendingEmptyRowsRef.count + rowRepeat, 1_048_576 + 1)
    pendingEmptyRowsRef.repeated = Math.min(pendingEmptyRowsRef.repeated + (rowRepeat - 1), maxExpandedRows + 1)
    return []
  }
  const extraRepeatedRows = pendingEmptyRowsRef.repeated + (rowRepeat - 1)
  if (extraRepeatedRows > budget.rows) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: `Sheet "${sheetLabel}" exceeds the maximum expanded row limit (${maxExpandedRows})`
      })
    })
  }
  if (rowRepeat > 1) {
    const extraRowRepeats = rowRepeat - 1
    if (extraRowRepeats > Math.floor(budget.cells / cells.length)) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `Sheet "${sheetLabel}" exceeds the maximum expanded cell limit (${maxExpandedCells})`
        })
      })
    }
    const rowStride = Math.max(1, rowChars)
    if (extraRowRepeats > Math.floor(budget.chars / rowStride)) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: `Sheet "${sheetLabel}" exceeds the maximum expanded text limit` })
      })
    }
    budget.cells -= extraRowRepeats * cells.length
    budget.chars -= extraRowRepeats * rowStride
  }
  budget.rows -= extraRepeatedRows
  const emitted: Array<ReadonlyArray<CellValue>> = []
  for (let r = 0; r < pendingEmptyRowsRef.count; r++) emitted.push(emptyRow)
  pendingEmptyRowsRef.count = 0
  pendingEmptyRowsRef.repeated = 0
  for (let r = 0; r < rowRepeat; r++) emitted.push(cells)
  return emitted
}

/**
 * Streams rows from an `.ods` archive in a single pass with O(1) memory,
 * accepting either a `Uint8Array` or a `Stream<Uint8Array>`.
 *
 * **Details**
 *
 * Decodes the ZIP archive via `effect/encoding/Zip` and parses `content.xml`
 * incrementally via `effect/encoding/Xml`, emitting rows from the named sheet
 * (or the first sheet when `sheet` is omitted) without loading the full
 * spreadsheet XML DOM into memory.
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const streamRows = <E = never, R = never>(
  input: Uint8Array | Stream.Stream<Uint8Array, E, R>,
  sheet?: string
): Stream.Stream<ReadonlyArray<CellValue>, OfficeError | E, R> =>
  Stream.suspend(() => {
    const bytesStream: Stream.Stream<Uint8Array, E, R> = isUint8Array(input) ? Stream.make(input) : input
    const targetLower = sheet === undefined ? undefined : Str.toLowerCase(sheet)
    let sawContentXml = false
    let foundSheet = false
    const archiveStream = bytesStream.pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.mapError((err): OfficeError | E =>
        Zip.isZipError(err)
          ? OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) })
          : err
      ),
      Stream.flatMap(
        (entry): Stream.Stream<ReadonlyArray<CellValue>, OfficeError | E, R> => {
          if (entry.header.type !== "File") return Stream.empty
          if (entry.header.path === "mimetype") {
            return Stream.fromEffect(
              Effect.suspend(() => {
                const chunks: Array<Uint8Array> = []
                let total = 0
                return entry.body.pipe(
                  Stream.mapEffect((chunk): Effect.Effect<void, OfficeError | E> => {
                    total += chunk.length
                    if (total > maxOdsMimetypeBytes) {
                      return Effect.fail(
                        OfficeError.make({
                          reason: Unsupported.make({
                            message: `OpenDocument mimetype entry exceeds maximum size (${maxOdsMimetypeBytes} bytes)`
                          })
                        })
                      )
                    }
                    chunks.push(chunk)
                    return Effect.void
                  }),
                  Stream.runDrain,
                  Effect.mapError((err): OfficeError | E =>
                    Zip.isZipError(err)
                      ? OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) })
                      : err
                  ),
                  Effect.flatMap(() => {
                    const actual = Str.trim(utf8Decode(Bytes.concat(chunks)))
                    if (actual === mimeType) return Effect.void
                    const preview = actual.length > 80 ? `${Str.slice(0, 80)(actual)}…` : actual
                    return Effect.fail(
                      OfficeError.make({
                        reason: Unsupported.make({ message: `Expected OpenDocument type ${mimeType}, got ${preview}` })
                      })
                    )
                  })
                )
              })
            ).pipe(Stream.drain)
          }
          if (entry.header.path !== "content.xml") return Stream.empty
          sawContentXml = true
          return Stream.suspend(() => {
            const pathStack: Array<string> = []
            let inTargetTable = false
            let currentSheetName = sheet ?? ""
            const rowStack: Array<
              { name: string; attributes: Readonly<Record<string, string>>; children: Array<string | Xml.Element> }
            > = []
            let rowNodeCount = 0
            let rowCharCount = 0
            const budget = makeOdfBudget()
            const maxExpandedRows = budget.rows
            const maxExpandedCells = budget.cells
            const pendingEmptyRowsRef = { count: 0, repeated: 0 }

            return entry.body.pipe(
              Stream.pipeThroughChannel(Xml.decode()),
              Stream.mapError((err): OfficeError | E =>
                Zip.isZipError(err)
                  ? OfficeError.make({ reason: InvalidArchive.make({ message: err.message, cause: err }) })
                  : Xml.isXmlError(err)
                  ? OfficeError.make({
                    reason: InvalidXml.make({ path: "content.xml", message: `content.xml: ${err.message}`, cause: err })
                  })
                  : err
              ),
              Stream.mapEffect((ev): Effect.Effect<ReadonlyArray<ReadonlyArray<CellValue>>, OfficeError> =>
                Effect.try({
                  try: () => {
                    if (ev._tag === "StartElement") {
                      if (rowStack.length > 0) {
                        rowNodeCount++
                        if (rowNodeCount > maxOdsStreamRowNodes) {
                          throw OfficeError.make({
                            reason: Unsupported.make({
                              message:
                                `Sheet "${currentSheetName}" row exceeds maximum streaming element limit (${maxOdsStreamRowNodes})`
                            })
                          })
                        }
                        rowCharCount += ev.name.length + 2 + odsAttrsCharSize(ev.attributes)
                        if (rowCharCount > maxOdsStreamRowChars) {
                          throw OfficeError.make({
                            reason: Unsupported.make({
                              message:
                                `Sheet "${currentSheetName}" row exceeds maximum streaming text size (${maxOdsStreamRowChars} chars)`
                            })
                          })
                        }
                        rowStack.push({ name: ev.name, attributes: ev.attributes, children: [] })
                      } else if (
                        inTargetTable &&
                        ev.name === "table:table-row" &&
                        pathStack.length >= 4 &&
                        pathStack[3] === "table:table" &&
                        Arr.every(Arr.drop(pathStack, 4), (tag) => rowContainerTags.has(tag))
                      ) {
                        rowNodeCount = 1
                        rowCharCount = ev.name.length + 2 + odsAttrsCharSize(ev.attributes)
                        if (rowCharCount > maxOdsStreamRowChars) {
                          throw OfficeError.make({
                            reason: Unsupported.make({
                              message:
                                `Sheet "${currentSheetName}" row exceeds maximum streaming text size (${maxOdsStreamRowChars} chars)`
                            })
                          })
                        }
                        rowStack.push({ name: ev.name, attributes: ev.attributes, children: [] })
                      } else if (
                        !foundSheet &&
                        ev.name === "table:table" &&
                        pathStack.length === 3 &&
                        pathStack[0] === "office:document-content" &&
                        pathStack[1] === "office:body" &&
                        pathStack[2] === "office:spreadsheet"
                      ) {
                        const tableName = ev.attributes["table:name"] ?? ""
                        if (targetLower === undefined || Str.toLowerCase(tableName) === targetLower) {
                          foundSheet = true
                          inTargetTable = true
                          currentSheetName = tableName
                        }
                      }
                      pathStack.push(ev.name)
                      return []
                    }
                    if (ev._tag === "Text") {
                      if (rowStack.length > 0) {
                        rowCharCount += ev.text.length
                        if (rowCharCount > maxOdsStreamRowChars) {
                          throw OfficeError.make({
                            reason: Unsupported.make({
                              message:
                                `Sheet "${currentSheetName}" row exceeds maximum streaming text size (${maxOdsStreamRowChars} chars)`
                            })
                          })
                        }
                        rowStack[rowStack.length - 1]!.children.push(ev.text)
                      }
                      return []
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
                          return []
                        }
                        return parseOdsRowElement(
                          node,
                          currentSheetName,
                          budget,
                          maxExpandedRows,
                          maxExpandedCells,
                          pendingEmptyRowsRef
                        )
                      }
                      if (inTargetTable && pathStack.length === 3) {
                        inTargetTable = false
                      }
                    }
                    return []
                  },
                  catch: (cause) =>
                    isOfficeError(cause)
                      ? cause
                      : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
                })
              ),
              Stream.flatMap((batch) => Stream.fromIterable(batch))
            )
          })
        },
        { concurrency: 1 }
      )
    )
    const verify = Stream.fromEffect(
      Effect.suspend(() => {
        if (!sawContentXml) {
          return Effect.fail(
            OfficeError.make({
              reason: MissingPart.make({ path: "content.xml", message: "OpenDocument archive is missing content.xml" })
            })
          )
        }
        if (!foundSheet) {
          return Effect.fail(
            OfficeError.make({
              reason: NotFound.make({
                message: sheet === undefined ? "Workbook has no sheets" : `There is no sheet "${sheet}"`
              })
            })
          )
        }
        return Effect.void
      })
    ).pipe(Stream.drain)
    return Stream.concat(archiveStream, verify)
  })

/**
 * Streams schema-validated records from an `.ods` archive in a single pass with
 * O(1) memory, accepting either a `Uint8Array` or a `Stream<Uint8Array>`.
 *
 * **Details**
 *
 * The first non-empty row names the columns; every subsequent row with at least
 * one value in a named column is decoded lazily through `schema`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const streamRecords = <S extends RecordSchema, E = never, R = never>(
  input: Uint8Array | Stream.Stream<Uint8Array, E, R>,
  sheet: string,
  schema: S
): Stream.Stream<S["Type"], OfficeError | Schema.SchemaError | E, S["DecodingServices"] | R> =>
  Stream.suspend(() => {
    const decodeRow = Schema.decodeUnknownEffect(schema, { errors: "all" })
    let names: Map<number, string> | undefined = undefined
    return streamRows(input, sheet).pipe(
      Stream.mapEffect(
        (row): Effect.Effect<Option.Option<S["Type"]>, OfficeError | Schema.SchemaError | E, S["DecodingServices"]> => {
          if (row.length === 0) return Effect.succeedNone
          if (names === undefined) {
            if (!Arr.some(row, (v) => v !== null)) return Effect.succeedNone
            const cols = new Map<number, string>()
            for (let c = 0; c < row.length; c++) {
              const name = headerSlotName(row[c]!)
              if (name !== undefined) cols.set(c, name)
            }
            names = cols
            return Effect.succeedNone
          }
          // Iterate only populated row positions (O(row.length)), avoiding multiplicative work on wide headers
          const rec: { [column: string]: CellValue } = {}
          let hasField = false
          for (let col = 0; col < row.length; col++) {
            const val = row[col]
            if (val === undefined || val === null) continue
            const name = names.get(col)
            if (name !== undefined) {
              Object.defineProperty(rec, name, { value: val, enumerable: true, writable: true, configurable: true })
              hasField = true
            }
          }
          if (!hasField) return Effect.succeedNone
          return decodeRow(rec).pipe(Effect.asSome)
        }
      ),
      Stream.filterMap((opt) => Option.isSome(opt) ? Result.succeed(opt.value) : Result.failVoid)
    )
  })
