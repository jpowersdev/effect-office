import {
  Convert,
  Detect,
  Docx,
  Eml,
  Epub,
  Markdown,
  Odp,
  Ods,
  Odt,
  type OfficeError,
  Opc,
  Pdf,
  Pptx,
  Xlsx
} from "@jpowersdev/effect-office"
import * as Arr from "effect/Array"
import * as Cause from "effect/Cause"
import * as Effect from "effect/Effect"
import * as Exit from "effect/Exit"
import * as FileSystem from "effect/FileSystem"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Path from "effect/Path"
import * as Random from "effect/Random"
import * as Record from "effect/Record"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import { type CliOpError, failOp } from "./errors.ts"

const CellScalar = Schema.Union([Schema.String, Schema.Finite, Schema.Boolean, Schema.Null])

const CellInputSchema = Schema.Union([
  CellScalar,
  Schema.Struct({ formula: Schema.String })
])

const NonNegativeInt = Schema.Int.check(Schema.isGreaterThanOrEqualTo(0))
const PositiveInt = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1))

const PlaceholderImageSpec = Schema.Struct({
  kind: Schema.Literal("image"),
  path: Schema.String,
  alt: Schema.optional(Schema.String),
  fit: Schema.optional(Schema.Literals(["contain", "cover", "stretch"]))
})

const PlaceholderTableSpec = Schema.Struct({
  kind: Schema.Literal("table"),
  rows: Schema.String.pipe(Schema.Array, Schema.Array),
  header: Schema.optional(Schema.Boolean),
  headerFill: Schema.optional(Schema.String),
  headerColor: Schema.optional(Schema.String),
  stripeFill: Schema.optional(Schema.String),
  columnWidths: Schema.Finite.pipe(Schema.Array, Schema.optional)
})

const PlaceholderSlideNumberSpec = Schema.Struct({
  kind: Schema.Literal("slideNumber")
})

const PlaceholderDateSpec = Schema.Struct({
  kind: Schema.Literal("date"),
  format: Schema.optional(Schema.Literals([
    "m/d/yyyy",
    "dddd, mmmm d, yyyy",
    "d mmmm yyyy",
    "mmmm d, yyyy",
    "d-mmm-yy",
    "mmmm yy",
    "mmm-yy",
    "m/d/yyyy h:mm AM/PM",
    "m/d/yyyy h:mm:ss AM/PM",
    "h:mm",
    "h:mm:ss",
    "h:mm AM/PM",
    "h:mm:ss AM/PM"
  ]))
})

const PlaceholderValueSpec = Schema.Union([
  Schema.String,
  Schema.Array(Schema.String),
  PlaceholderImageSpec,
  PlaceholderTableSpec,
  PlaceholderSlideNumberSpec,
  PlaceholderDateSpec
])

const SlideRevealSpec = Schema.Literals([
  "by-paragraph",
  "fade-by-paragraph",
  "fly-in-by-paragraph"
])

const SlideAnimationSpec = Schema.Struct({
  target: Schema.String,
  effect: Schema.optional(Schema.Literals(["appear", "fade", "flyIn", "wipe"])),
  trigger: Schema.optional(Schema.Literals(["click", "withPrevious", "afterPrevious"])),
  durationMs: Schema.optional(Schema.Finite),
  delayMs: Schema.optional(Schema.Finite),
  byParagraph: Schema.optional(Schema.Boolean),
  fromParagraph: Schema.optional(NonNegativeInt)
})

export const PatchOpSchema = Schema.Union([
  Schema.Struct({
    op: Schema.Literal("setMetadata"),
    title: Schema.optional(Schema.String),
    author: Schema.optional(Schema.String),
    subject: Schema.optional(Schema.String),
    description: Schema.optional(Schema.String),
    keywords: Schema.optional(Schema.String)
  }),
  Schema.Struct({
    op: Schema.Literal("replaceText"),
    search: Schema.String,
    replacement: Schema.String
  }),
  // Word
  Schema.Struct({
    op: Schema.Literal("setTableCell"),
    tableIndex: NonNegativeInt,
    row: NonNegativeInt,
    col: NonNegativeInt,
    text: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("appendMarkdown"),
    markdown: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("appendHtml"),
    html: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("acceptTrackedChanges")
  }),
  Schema.Struct({
    op: Schema.Literal("asDocument")
  }),
  // Spreadsheets (Xlsx / Ods)
  Schema.Struct({
    op: Schema.Literal("addSheet"),
    name: Schema.String,
    rows: CellInputSchema.pipe(Schema.Array, Schema.Array)
  }),
  Schema.Struct({
    op: Schema.Literal("renameSheet"),
    from: Schema.String,
    to: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("removeSheet"),
    name: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("setCells"),
    sheet: Schema.String,
    cells: Schema.Record(Schema.String, CellInputSchema)
  }),
  Schema.Struct({
    op: Schema.Literal("appendRows"),
    sheet: Schema.String,
    rows: CellInputSchema.pipe(Schema.Array, Schema.Array)
  }),
  Schema.Struct({
    op: Schema.Literal("insertRows"),
    sheet: Schema.String,
    at: PositiveInt,
    count: Schema.optional(PositiveInt)
  }),
  Schema.Struct({
    op: Schema.Literal("deleteRows"),
    sheet: Schema.String,
    at: PositiveInt,
    count: Schema.optional(PositiveInt)
  }),
  Schema.Struct({
    op: Schema.Literal("setColumns"),
    sheet: Schema.String,
    columns: Schema.Record(Schema.String, Schema.Finite)
  }),
  Schema.Struct({
    op: Schema.Literal("mergeCells"),
    sheet: Schema.String,
    range: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("freezePanes"),
    sheet: Schema.String,
    rows: Schema.optional(NonNegativeInt),
    columns: Schema.optional(NonNegativeInt)
  }),
  Schema.Struct({
    op: Schema.Literal("asWorkbook")
  }),
  // PowerPoint / Odp
  Schema.Struct({
    op: Schema.Literal("addSlide"),
    layout: Schema.optional(Schema.String),
    title: Schema.optional(Schema.String),
    body: Schema.String.pipe(Schema.Array, Schema.optional),
    placeholders: Schema.optional(Schema.Record(Schema.String, PlaceholderValueSpec)),
    notes: Schema.optional(Schema.String),
    background: Schema.optional(Schema.String),
    reveal: Schema.optional(SlideRevealSpec),
    animations: SlideAnimationSpec.pipe(Schema.Array, Schema.optional)
  }),
  Schema.Struct({
    op: Schema.Literal("fillPlaceholders"),
    slideIndex: PositiveInt,
    title: Schema.optional(Schema.String),
    body: Schema.String.pipe(Schema.Array, Schema.optional),
    placeholders: Schema.optional(Schema.Record(Schema.String, PlaceholderValueSpec))
  }),
  Schema.Struct({
    op: Schema.Literal("setNotes"),
    slideIndex: PositiveInt,
    notes: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("dropSlidesByTitle"),
    title: Schema.String
  }),
  Schema.Struct({
    op: Schema.Literal("asPresentation")
  }),
  // PDF
  Schema.Struct({
    op: Schema.Literal("fillForm"),
    values: Schema.Record(Schema.String, Schema.Union([Schema.String, Schema.Boolean])),
    flatten: Schema.optional(Schema.Boolean)
  }),
  Schema.Struct({
    op: Schema.Literal("rotate"),
    degrees: Schema.Literals([0, 90, 180, 270]),
    pages: PositiveInt.pipe(Schema.Array, Schema.optional)
  }),
  Schema.Struct({
    op: Schema.Literal("stamp"),
    text: Schema.String,
    x: Schema.optional(Schema.Finite),
    y: Schema.optional(Schema.Finite),
    size: Schema.optional(Schema.Finite),
    color: Schema.optional(Schema.String),
    rotate: Schema.optional(Schema.Finite),
    opacity: Schema.optional(Schema.Finite),
    pages: PositiveInt.pipe(Schema.Array, Schema.optional)
  }),
  Schema.Struct({
    op: Schema.Literal("keepPages"),
    pages: Schema.Array(PositiveInt)
  }),
  Schema.Struct({
    op: Schema.Literal("dropPages"),
    pages: Schema.Array(PositiveInt)
  }),
  // Email
  Schema.Struct({
    op: Schema.Literal("setHeader"),
    name: Schema.String,
    value: Schema.String
  })
])

export type PatchOp = typeof PatchOpSchema.Type

export const PatchSpecSchema = Schema.Struct({
  ops: Schema.Array(PatchOpSchema)
})

export type PatchSpec = typeof PatchSpecSchema.Type

export const decodePatchJson = (raw: string): Effect.Effect<PatchSpec, CliOpError> =>
  Schema.decodeEffect(Schema.fromJsonString(PatchSpecSchema))(raw, { onExcessProperty: "error" }).pipe(
    Effect.mapError((err) => failOp(`Invalid patch specification: ${String(err)}`))
  )

const toXlsxInput = (v: typeof CellInputSchema.Type): Xlsx.Input =>
  v !== null && typeof v === "object" ? Xlsx.formula(v.formula) : v

const toOdsInput = (v: typeof CellInputSchema.Type): Ods.CellInput =>
  v !== null && typeof v === "object" ? Ods.formula(v.formula) : v

const runSyncOp = <A>(thunk: () => A): Effect.Effect<A, CliOpError> =>
  Effect.try({
    try: thunk,
    catch: (cause) => failOp(cause instanceof Error ? cause.message : String(cause))
  })

const maxExcelRow = 1_048_576

interface SimpleXmlNode {
  readonly name: string
  readonly attributes: Readonly<Record<string, string>>
  readonly children: ReadonlyArray<string | SimpleXmlNode>
}

const localName = (name: string): string =>
  Str.indexOf(":")(name).pipe(
    Option.map((idx) => Str.slice(idx + 1)(name)),
    Option.getOrElse(() => name)
  )

const findRelationshipId = (attributes: Readonly<Record<string, string>>): string | undefined => {
  for (const [k, v] of Record.toEntries(attributes)) {
    if (k === "id" || Str.endsWith(":id")(k)) return v
  }
  return undefined
}

const findSheetPartPath = (wb: Xlsx.Workbook, sheetName: string): string | undefined => {
  const wbXml = Opc.getXml(wb.package, wb.main) as SimpleXmlNode | undefined
  if (wbXml === undefined) return undefined
  const lower = Str.toLowerCase(sheetName)
  const rels = Opc.relationships(wb.package, wb.main)
  const walk = (node: SimpleXmlNode): string | undefined => {
    if (localName(node.name) === "sheet" && Str.toLowerCase(node.attributes.name ?? "") === lower) {
      const rId = findRelationshipId(node.attributes)
      if (rId !== undefined) {
        const rel = Arr.findFirst(rels, (r) => r.id === rId)
        if (Option.isSome(rel)) return rel.value.path
      }
    }
    for (const child of node.children) {
      if (typeof child !== "string") {
        const found = walk(child)
        if (found !== undefined) return found
      }
    }
    return undefined
  }
  return walk(wbXml)
}

const refAttrElements = new Set([
  "f",
  "mergeCell",
  "autoFilter",
  "sortState",
  "hyperlink",
  "comment",
  "table"
])

const sqrefAttrElements = new Set(["dataValidation", "conditionalFormatting"])

const parseSheetExtraParts = (
  wb: Xlsx.Workbook,
  sheetName: string
): Effect.Effect<
  {
    readonly workbook: Xlsx.Workbook
    readonly sheetPath: string | undefined
    readonly extraPaths: ReadonlyArray<string>
  },
  OfficeError.OfficeError
> =>
  Effect.gen(function*() {
    const sheetPath = findSheetPartPath(wb, sheetName)
    if (sheetPath === undefined) {
      return { workbook: wb, sheetPath: undefined, extraPaths: [] }
    }
    const extraPaths: Array<string> = []
    for (const relType of ["comments", "table"] as const) {
      for (const relPath of Opc.related(wb.package, sheetPath, relType)) {
        if (wb.package.parts.has(relPath)) extraPaths.push(relPath)
      }
    }
    if (extraPaths.length === 0) {
      return { workbook: wb, sheetPath, extraPaths }
    }
    const parsedPkg = yield* Opc.parseParts(wb.package, extraPaths)
    return {
      workbook: { ...wb, package: parsedPkg },
      sheetPath,
      extraPaths
    }
  })

/**
 * Finds the highest 1-based row index `>= atRow` referenced by any worksheet
 * construct that `Xlsx.insertRows` shifts (cells, explicit and implicit rows,
 * merges, comments, hyperlinks, filters, sort states, validations, conditional
 * formatting, and parsed table parts), returning the updated workbook with
 * related parts parsed so `Xlsx.insertRows` also shifts table definitions.
 */
const maxSheetRowAtOrAfter = (
  wb: Xlsx.Workbook,
  sheetName: string,
  atRow: number
): Effect.Effect<{ readonly maxRow: number; readonly workbook: Xlsx.Workbook }, CliOpError | OfficeError.OfficeError> =>
  Effect.gen(function*() {
    let maxRow = 0
    const consider = (r: number): void => {
      if (Number.isInteger(r) && r >= atRow && r > maxRow) maxRow = r
    }
    const considerRefText = (text: string): void => {
      const regex = /[A-Za-z]+(\d+)/g
      let m: RegExpExecArray | null = regex.exec(text)
      while (m !== null) {
        consider(Number(m[1]))
        m = regex.exec(text)
      }
    }
    const scanXml = (node: SimpleXmlNode): void => {
      const name = localName(node.name)
      if (name === "sheetData") {
        let lastRow = 0
        for (const ch of node.children) {
          if (typeof ch === "string") continue
          if (localName(ch.name) === "row") {
            const explicit = ch.attributes.r === undefined ? NaN : Number(ch.attributes.r)
            lastRow = Number.isInteger(explicit) && explicit > 0 ? explicit : lastRow + 1
            consider(lastRow)
          }
          scanXml(ch)
        }
        return
      }
      if (name === "row" && node.attributes.r !== undefined) {
        consider(Number(node.attributes.r))
      } else if (name === "c" && node.attributes.r !== undefined) {
        considerRefText(node.attributes.r)
      } else if (refAttrElements.has(name) && node.attributes.ref !== undefined) {
        considerRefText(node.attributes.ref)
      } else if (sqrefAttrElements.has(name) && node.attributes.sqref !== undefined) {
        considerRefText(node.attributes.sqref)
      } else if (name === "sqref") {
        for (const ch of node.children) {
          if (typeof ch === "string") considerRefText(ch)
        }
      }
      for (const child of node.children) {
        if (typeof child !== "string") scanXml(child)
      }
    }

    const sheetCells = yield* runSyncOp(() => Xlsx.cells(wb, sheetName))
    for (const cell of sheetCells) {
      considerRefText(cell.address)
    }
    const { extraPaths, sheetPath, workbook } = yield* parseSheetExtraParts(wb, sheetName)
    if (sheetPath !== undefined) {
      const sheetXml = Opc.getXml(workbook.package, sheetPath) as SimpleXmlNode | undefined
      if (sheetXml !== undefined) scanXml(sheetXml)
      for (const relPath of extraPaths) {
        const relXml = Opc.getXml(workbook.package, relPath) as SimpleXmlNode | undefined
        if (relXml !== undefined) scanXml(relXml)
      }
    }
    return { maxRow, workbook }
  })

const isPdfEncryptionError = (err: OfficeError.OfficeError): boolean => {
  if (err.reason._tag !== "Unsupported") return false
  const msg = Str.toLowerCase(err.message)
  return Str.includes("password")(msg) || Str.includes("encrypt")(msg)
}

const validatePdfPages = (
  pages: ReadonlyArray<number>,
  pageCount: number,
  opName: string
): Effect.Effect<void, CliOpError> => {
  for (const p of pages) {
    if (!Number.isInteger(p) || p < 1 || p > pageCount) {
      return Effect.fail(failOp(`${opName}: page ${p} is out of range (document has ${pageCount} pages)`))
    }
  }
  return Effect.void
}

export interface ApplyPatchOptions {
  readonly filename?: string | undefined
  readonly password?: string | undefined
  readonly allowDecrypt?: boolean | undefined
  readonly baseDir: string
}

export const applyPatch = (
  bytes: Uint8Array,
  spec: PatchSpec,
  options: ApplyPatchOptions
): Effect.Effect<
  { readonly format: Detect.FormatId; readonly bytes: Uint8Array; readonly applied: number },
  CliOpError | OfficeError.OfficeError,
  FileSystem.FileSystem | Path.Path
> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const detectedOpt = yield* Detect.detect(bytes, { filename: options.filename })
    if (Option.isNone(detectedOpt)) {
      return yield* failOp(
        `Could not detect file format${options.filename === undefined ? "" : ` for "${options.filename}"`}`
      )
    }
    const format = detectedOpt.value.format

    switch (format) {
      case "docx":
      case "dotx":
      case "docm": {
        let doc = yield* Docx.decode(bytes)
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
              doc = Docx.setMetadata(doc, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.subject === undefined ? {} : { subject: op.subject }),
                ...(op.description === undefined ? {} : { description: op.description }),
                ...(op.keywords === undefined ? {} : { keywords: op.keywords })
              })
              break
            case "replaceText":
              doc = Docx.replaceText(doc, op.search, op.replacement)
              break
            case "setTableCell": {
              const tables = doc.pipe(Docx.nodes, Arr.filter((n) => n.kind === "Table"))
              const targetTable = tables[op.tableIndex]
              if (targetTable === undefined) {
                return yield* failOp(`Docx has no table at index ${op.tableIndex} (found ${tables.length})`)
              }
              const rows = Docx.tableRows(targetTable)
              if (op.row >= rows.length || op.col >= (rows[op.row]?.length ?? 0)) {
                return yield* failOp(
                  `Table ${op.tableIndex} has no cell at row ${op.row}, col ${op.col} (${rows.length} rows)`
                )
              }
              let seen = 0
              doc = yield* runSyncOp(() =>
                Docx.flatMap(doc, (node) => {
                  if (node.kind !== "Table") return [node]
                  if (seen++ !== op.tableIndex) return [node]
                  return [Docx.setTableCell(node, op.row, op.col, op.text)]
                })
              )
              break
            }
            case "appendMarkdown":
              doc = Convert.appendMarkdownToDocx(doc, Markdown.decodeString(op.markdown))
              break
            case "appendHtml":
              doc = Convert.appendHtmlToDocx(doc, op.html)
              break
            case "acceptTrackedChanges":
              doc = Docx.acceptTrackedChanges(doc)
              break
            case "asDocument":
              doc = Docx.asDocument(doc)
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Docx.encode(doc), applied: spec.ops.length }
      }

      case "xlsx":
      case "xltx":
      case "xlsm": {
        let wb = yield* Xlsx.decode(bytes)
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
              wb = Xlsx.setMetadata(wb, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.subject === undefined ? {} : { subject: op.subject }),
                ...(op.description === undefined ? {} : { description: op.description }),
                ...(op.keywords === undefined ? {} : { keywords: op.keywords })
              })
              break
            case "addSheet":
              wb = yield* runSyncOp(() => Xlsx.addSheet(wb, op.name, Arr.map(op.rows, (r) => Arr.map(r, toXlsxInput))))
              break
            case "renameSheet":
              wb = yield* runSyncOp(() => Xlsx.renameSheet(wb, op.from, op.to))
              break
            case "removeSheet":
              wb = yield* runSyncOp(() => Xlsx.removeSheet(wb, op.name))
              break
            case "setCells": {
              const mapped: Record<string, Xlsx.Input> = {}
              for (const [addr, val] of Record.toEntries(op.cells)) mapped[addr] = toXlsxInput(val)
              wb = yield* runSyncOp(() => Xlsx.setCells(wb, op.sheet, mapped))
              break
            }
            case "appendRows":
              wb = yield* runSyncOp(() =>
                Xlsx.appendRows(wb, op.sheet, Arr.map(op.rows, (r) => Arr.map(r, toXlsxInput)))
              )
              break
            case "insertRows": {
              const count = op.count ?? 1
              if (op.at > maxExcelRow || count > maxExcelRow) {
                return yield* failOp(`insertRows at=${op.at}, count=${count} exceeds Excel row limit (${maxExcelRow})`)
              }
              const { maxRow, workbook } = yield* maxSheetRowAtOrAfter(wb, op.sheet, op.at)
              if (maxRow > 0 && maxRow + count > maxExcelRow) {
                return yield* failOp(
                  `insertRows (count=${count}) would push row ${maxRow} past Excel's maximum row (${maxExcelRow})`
                )
              }
              wb = yield* runSyncOp(() => Xlsx.insertRows(workbook, op.sheet, op.at, count))
              break
            }
            case "deleteRows": {
              const count = op.count ?? 1
              if (op.at > maxExcelRow || count > maxExcelRow) {
                return yield* failOp(`deleteRows at=${op.at}, count=${count} exceeds Excel row limit (${maxExcelRow})`)
              }
              const { workbook } = yield* parseSheetExtraParts(wb, op.sheet)
              wb = yield* runSyncOp(() => Xlsx.deleteRows(workbook, op.sheet, op.at, count))
              break
            }
            case "setColumns":
              wb = yield* runSyncOp(() => Xlsx.setColumns(wb, op.sheet, op.columns))
              break
            case "mergeCells":
              wb = yield* runSyncOp(() => Xlsx.mergeCells(wb, op.sheet, op.range))
              break
            case "freezePanes":
              wb = yield* runSyncOp(() =>
                Xlsx.freezePanes(wb, op.sheet, {
                  ...(op.rows === undefined ? {} : { rows: op.rows }),
                  ...(op.columns === undefined ? {} : { columns: op.columns })
                })
              )
              break
            case "asWorkbook":
              wb = Xlsx.asWorkbook(wb)
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Xlsx.encode(wb), applied: spec.ops.length }
      }

      case "pptx":
      case "potx":
      case "pptm": {
        let deck = yield* Pptx.decode(bytes)
        const resolvePlaceholders = Effect.fnUntraced(function*(
          placeholders: Readonly<Record<string, typeof PlaceholderValueSpec.Type>>
        ) {
          const resolved: Record<string, Pptx.PlaceholderContent> = {}
          for (const [slotKey, slotVal] of Record.toEntries(placeholders)) {
            if (typeof slotVal === "string" || !("kind" in slotVal)) {
              resolved[slotKey] = slotVal
            } else if (slotVal.kind === "slideNumber") {
              resolved[slotKey] = Pptx.slideNumber()
            } else if (slotVal.kind === "date") {
              resolved[slotKey] = Pptx.date({ format: slotVal.format })
            } else if (slotVal.kind === "image") {
              const imgPath = pathApi.resolve(options.baseDir, slotVal.path)
              const imgBytes = yield* fs.readFile(imgPath).pipe(
                Effect.mapError((err) => failOp(`Could not read image "${slotVal.path}": ${String(err)}`))
              )
              resolved[slotKey] = Pptx.placeholderImage(imgBytes, {
                ...(slotVal.alt === undefined ? {} : { alt: slotVal.alt }),
                ...(slotVal.fit === undefined ? {} : { fit: slotVal.fit })
              })
            } else {
              resolved[slotKey] = Pptx.placeholderTable(slotVal.rows, {
                ...(slotVal.header === undefined ? {} : { header: slotVal.header }),
                ...(slotVal.headerFill === undefined ? {} : { headerFill: slotVal.headerFill }),
                ...(slotVal.headerColor === undefined ? {} : { headerColor: slotVal.headerColor }),
                ...(slotVal.stripeFill === undefined ? {} : { stripeFill: slotVal.stripeFill }),
                ...(slotVal.columnWidths === undefined ? {} : { columnWidths: slotVal.columnWidths })
              })
            }
          }
          return resolved
        })
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
              deck = Pptx.setMetadata(deck, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.subject === undefined ? {} : { subject: op.subject }),
                ...(op.description === undefined ? {} : { description: op.description }),
                ...(op.keywords === undefined ? {} : { keywords: op.keywords })
              })
              break
            case "replaceText":
              deck = Pptx.replaceText(deck, op.search, op.replacement)
              break
            case "addSlide": {
              const layout = op.layout ?? "Title and Content"
              const resolvedPlaceholders = yield* resolvePlaceholders(op.placeholders ?? {})
              const newSlide = Pptx.slide(layout, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.body === undefined ? {} : { body: op.body }),
                ...(op.placeholders === undefined ? {} : { placeholders: resolvedPlaceholders }),
                ...(op.notes === undefined ? {} : { notes: op.notes }),
                ...(op.background === undefined ? {} : { background: op.background }),
                ...(op.reveal === undefined ? {} : { reveal: op.reveal }),
                ...(op.animations === undefined ? {} : { animations: op.animations })
              })
              deck = yield* runSyncOp(() => Pptx.append(deck, [newSlide]))
              break
            }
            case "fillPlaceholders": {
              const nodes = Pptx.nodes(deck)
              const target = nodes[op.slideIndex - 1]
              if (target === undefined) {
                return yield* failOp(`Slide ${op.slideIndex} does not exist (deck has ${nodes.length} slides)`)
              }
              const resolvedPlaceholders = yield* resolvePlaceholders(op.placeholders ?? {})
              deck = yield* runSyncOp(() =>
                Pptx.fillPlaceholders(deck, target, {
                  title: op.title,
                  body: op.body,
                  placeholders: resolvedPlaceholders
                })
              )
              break
            }
            case "setNotes": {
              const nodes = Pptx.nodes(deck)
              const target = nodes[op.slideIndex - 1]
              if (target === undefined) {
                return yield* failOp(`Slide ${op.slideIndex} does not exist (deck has ${nodes.length} slides)`)
              }
              deck = Pptx.setNotes(deck, target, op.notes)
              break
            }
            case "dropSlidesByTitle":
              deck = Pptx.flatMap(deck, (node) => node.title === op.title ? [] : [node])
              break
            case "asPresentation":
              deck = Pptx.asPresentation(deck)
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Pptx.encode(deck), applied: spec.ops.length }
      }

      case "pdf": {
        let doc: Pdf.Document
        if (options.allowDecrypt === true) {
          doc = yield* Pdf.decode(
            bytes,
            options.password === undefined ? undefined : { password: options.password }
          )
        } else {
          // Probe with a random password: unencrypted PDFs ignore options.password
          // and decode in one pass, while any PDF with a real /Encrypt trailer
          // dictionary (including empty-password PDFs) fails password verification.
          const r1 = yield* Random.nextIntBetween(0, 1_000_000_000)
          const r2 = yield* Random.nextIntBetween(0, 1_000_000_000)
          const probeExit = yield* Pdf.decode(bytes, { password: `\u0000__probe_${r1}_${r2}__` }).pipe(Effect.exit)
          if (Exit.isSuccess(probeExit)) {
            doc = probeExit.value
          } else {
            const errOpt = Cause.findErrorOption(probeExit.cause)
            if (Option.isSome(errOpt) && isPdfEncryptionError(errOpt.value)) {
              return yield* failOp(
                "PDF write encryption is unsupported; patching an encrypted PDF would remove encryption. Pass --allow-decrypt with a separate --output file to write an unencrypted copy."
              )
            }
            return yield* Effect.failCause(probeExit.cause)
          }
        }
        for (const op of spec.ops) {
          const pageCount = Pdf.pages(doc).length
          switch (op.op) {
            case "setMetadata":
              if (op.description !== undefined) {
                return yield* failOp(
                  `PDF setMetadata does not support "description"; use title, author, subject, or keywords`
                )
              }
              doc = Pdf.setMetadata(doc, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.subject === undefined ? {} : { subject: op.subject }),
                ...(op.keywords === undefined ? {} : { keywords: op.keywords })
              })
              break
            case "fillForm":
              doc = Pdf.fillForm(doc, op.values, op.flatten === undefined ? undefined : { flatten: op.flatten })
              break
            case "rotate": {
              if (op.pages !== undefined) {
                if (op.pages.length === 0) return yield* failOp("rotate: pages list cannot be empty")
                yield* validatePdfPages(op.pages, pageCount, "rotate")
              }
              const targetSet = op.pages === undefined ? undefined : new Set(op.pages)
              let idx = 0
              doc = Pdf.flatMap(doc, (page) => {
                const pageNum = ++idx
                return targetSet === undefined || targetSet.has(pageNum)
                  ? [Pdf.rotate(page, op.degrees)]
                  : [page]
              })
              break
            }
            case "stamp":
              if (op.pages !== undefined) {
                if (op.pages.length === 0) return yield* failOp("stamp: pages list cannot be empty")
                yield* validatePdfPages(op.pages, pageCount, "stamp")
              }
              doc = Pdf.stamp(doc, {
                text: op.text,
                ...(op.x === undefined ? {} : { x: op.x }),
                ...(op.y === undefined ? {} : { y: op.y }),
                ...(op.size === undefined ? {} : { size: op.size }),
                ...(op.color === undefined ? {} : { color: op.color }),
                ...(op.rotate === undefined ? {} : { rotate: op.rotate }),
                ...(op.opacity === undefined ? {} : { opacity: op.opacity }),
                ...(op.pages === undefined ? {} : { pages: Arr.map(op.pages, Num.subtract(1)) })
              })
              break
            case "keepPages": {
              if (op.pages.length === 0) {
                return yield* failOp("keepPages: must keep at least 1 page")
              }
              yield* validatePdfPages(op.pages, pageCount, "keepPages")
              const keep = new Set(op.pages)
              let idx = 0
              doc = Pdf.flatMap(doc, (page) => keep.has(++idx) ? [page] : [])
              break
            }
            case "dropPages": {
              yield* validatePdfPages(op.pages, pageCount, "dropPages")
              const drop = new Set(op.pages)
              if (drop.size >= pageCount) {
                return yield* failOp(`dropPages: cannot remove all ${pageCount} pages from a PDF`)
              }
              let idx = 0
              doc = Pdf.flatMap(doc, (page) => drop.has(++idx) ? [] : [page])
              break
            }
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Pdf.encode(doc), applied: spec.ops.length }
      }

      case "odt": {
        let doc = yield* Odt.decode(bytes)
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
              doc = Odt.setMetadata(doc, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.subject === undefined ? {} : { subject: op.subject }),
                ...(op.description === undefined ? {} : { description: op.description }),
                ...(op.keywords === undefined ? {} : { keywords: op.keywords })
              })
              break
            case "replaceText":
              doc = Odt.replaceText(doc, op.search, op.replacement)
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Odt.encode(doc), applied: spec.ops.length }
      }

      case "ods": {
        let wb = yield* Ods.decode(bytes)
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
              wb = Ods.setMetadata(wb, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.subject === undefined ? {} : { subject: op.subject }),
                ...(op.description === undefined ? {} : { description: op.description }),
                ...(op.keywords === undefined ? {} : { keywords: op.keywords })
              })
              break
            case "addSheet":
              wb = yield* runSyncOp(() => Ods.addSheet(wb, op.name, Arr.map(op.rows, (r) => Arr.map(r, toOdsInput))))
              break
            case "renameSheet":
              wb = yield* runSyncOp(() => Ods.renameSheet(wb, op.from, op.to))
              break
            case "removeSheet":
              wb = yield* runSyncOp(() => Ods.removeSheet(wb, op.name))
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Ods.encode(wb), applied: spec.ops.length }
      }

      case "odp": {
        let deck = yield* Odp.decode(bytes)
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
              deck = Odp.setMetadata(deck, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.subject === undefined ? {} : { subject: op.subject }),
                ...(op.description === undefined ? {} : { description: op.description }),
                ...(op.keywords === undefined ? {} : { keywords: op.keywords })
              })
              break
            case "replaceText":
              deck = Odp.replaceText(deck, op.search, op.replacement)
              break
            case "addSlide":
              if (
                op.layout !== undefined || op.placeholders !== undefined || op.background !== undefined ||
                op.reveal !== undefined || op.animations !== undefined
              ) {
                return yield* failOp(
                  `ODP addSlide only supports title, body, and notes (not layout, placeholders, background, reveal, or animations)`
                )
              }
              deck = Odp.append(deck, [
                Odp.slide({
                  ...(op.title === undefined ? {} : { title: op.title }),
                  ...(op.body === undefined ? {} : { body: op.body }),
                  ...(op.notes === undefined ? {} : { notes: op.notes })
                })
              ])
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Odp.encode(deck), applied: spec.ops.length }
      }

      case "epub": {
        let book = yield* Epub.decode(bytes)
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
              if (op.subject !== undefined || op.keywords !== undefined) {
                return yield* failOp(`EPUB setMetadata only supports title, author, and description`)
              }
              book = Epub.setMetadata(book, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.author === undefined ? {} : { author: op.author }),
                ...(op.description === undefined ? {} : { description: op.description })
              })
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Epub.encode(book), applied: spec.ops.length }
      }

      case "eml": {
        let email = yield* Eml.decode(bytes)
        for (const op of spec.ops) {
          switch (op.op) {
            case "replaceText":
              email = Eml.replaceText(email, op.search, op.replacement)
              break
            case "setHeader":
              email = Eml.setHeader(email, op.name, op.value)
              break
            default:
              return yield* failOp(`Operation "${op.op}" is not supported for format "${format}"`)
          }
        }
        return { format, bytes: yield* Eml.encode(email), applied: spec.ops.length }
      }

      default:
        return yield* failOp(`Patching is not supported for format "${format}"`)
    }
  })
