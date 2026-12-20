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
  Pdf,
  Pptx,
  Xlsx
} from "@jpowersdev/effect-office"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Path from "effect/Path"
import * as Record from "effect/Record"
import * as Schema from "effect/Schema"
import { type CliOpError, failOp } from "./errors.ts"

const CellScalar = Schema.Union([Schema.String, Schema.Finite, Schema.Boolean, Schema.Null])

const CellInputSchema = Schema.Union([
  CellScalar,
  Schema.Struct({ formula: Schema.String })
])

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

const PlaceholderValueSpec = Schema.Union([
  Schema.String,
  Schema.Array(Schema.String),
  PlaceholderImageSpec,
  PlaceholderTableSpec
])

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
    tableIndex: Schema.Finite,
    row: Schema.Finite,
    col: Schema.Finite,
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
    at: Schema.Finite,
    count: Schema.optional(Schema.Finite)
  }),
  Schema.Struct({
    op: Schema.Literal("deleteRows"),
    sheet: Schema.String,
    at: Schema.Finite,
    count: Schema.optional(Schema.Finite)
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
    rows: Schema.optional(Schema.Finite),
    columns: Schema.optional(Schema.Finite)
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
    background: Schema.optional(Schema.String)
  }),
  Schema.Struct({
    op: Schema.Literal("setNotes"),
    slideIndex: Schema.Finite,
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
    pages: Schema.Finite.pipe(Schema.Array, Schema.optional)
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
    pages: Schema.Finite.pipe(Schema.Array, Schema.optional)
  }),
  Schema.Struct({
    op: Schema.Literal("keepPages"),
    pages: Schema.Array(Schema.Finite)
  }),
  Schema.Struct({
    op: Schema.Literal("dropPages"),
    pages: Schema.Array(Schema.Finite)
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
  Schema.decodeEffect(Schema.fromJsonString(PatchSpecSchema))(raw).pipe(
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

export interface ApplyPatchOptions {
  readonly filename?: string | undefined
  readonly password?: string | undefined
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
              const targetIdx = op.tableIndex
              let seen = 0
              let matched = false
              doc = yield* runSyncOp(() =>
                Docx.flatMap(doc, (node) => {
                  if (node.kind !== "Table") return [node]
                  if (seen++ !== targetIdx) return [node]
                  matched = true
                  return [Docx.setTableCell(node, op.row, op.col, op.text)]
                })
              )
              if (!matched) return yield* failOp(`Docx has no table at index ${targetIdx}`)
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
            case "insertRows":
              wb = yield* runSyncOp(() => Xlsx.insertRows(wb, op.sheet, op.at, op.count ?? 1))
              break
            case "deleteRows":
              wb = yield* runSyncOp(() => Xlsx.deleteRows(wb, op.sheet, op.at, op.count ?? 1))
              break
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
              const resolvedPlaceholders: Record<string, Pptx.PlaceholderContent> = {}
              if (op.placeholders !== undefined) {
                for (const [slotKey, slotVal] of Record.toEntries(op.placeholders)) {
                  if (typeof slotVal === "string" || !("kind" in slotVal)) {
                    resolvedPlaceholders[slotKey] = slotVal
                  } else if (slotVal.kind === "image") {
                    const imgPath = pathApi.resolve(options.baseDir, slotVal.path)
                    const imgBytes = yield* fs.readFile(imgPath).pipe(
                      Effect.mapError((err) => failOp(`Could not read image "${slotVal.path}": ${String(err)}`))
                    )
                    resolvedPlaceholders[slotKey] = Pptx.placeholderImage(imgBytes, {
                      ...(slotVal.alt === undefined ? {} : { alt: slotVal.alt }),
                      ...(slotVal.fit === undefined ? {} : { fit: slotVal.fit })
                    })
                  } else {
                    resolvedPlaceholders[slotKey] = Pptx.placeholderTable(slotVal.rows, {
                      ...(slotVal.header === undefined ? {} : { header: slotVal.header }),
                      ...(slotVal.headerFill === undefined ? {} : { headerFill: slotVal.headerFill }),
                      ...(slotVal.headerColor === undefined ? {} : { headerColor: slotVal.headerColor }),
                      ...(slotVal.stripeFill === undefined ? {} : { stripeFill: slotVal.stripeFill }),
                      ...(slotVal.columnWidths === undefined ? {} : { columnWidths: slotVal.columnWidths })
                    })
                  }
                }
              }
              const newSlide = Pptx.slide(layout, {
                ...(op.title === undefined ? {} : { title: op.title }),
                ...(op.body === undefined ? {} : { body: op.body }),
                ...(op.placeholders === undefined ? {} : { placeholders: resolvedPlaceholders }),
                ...(op.notes === undefined ? {} : { notes: op.notes }),
                ...(op.background === undefined ? {} : { background: op.background })
              })
              deck = yield* runSyncOp(() => Pptx.append(deck, [newSlide]))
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
        let doc = yield* Pdf.decode(
          bytes,
          options.password === undefined ? undefined : { password: options.password }
        )
        for (const op of spec.ops) {
          switch (op.op) {
            case "setMetadata":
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
              const keep = new Set(op.pages)
              let idx = 0
              doc = Pdf.flatMap(doc, (page) => keep.has(++idx) ? [page] : [])
              break
            }
            case "dropPages": {
              const drop = new Set(op.pages)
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
