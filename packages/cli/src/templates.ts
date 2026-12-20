import { Detect, Docx, type OfficeError, Pptx, Xlsx } from "@jpowersdev/effect-office"
import * as Arr from "effect/Array"
import * as Config from "effect/Config"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Option from "effect/Option"
import * as Order from "effect/Order"
import * as Path from "effect/Path"
import * as Record from "effect/Record"
import * as Schema from "effect/Schema"
import * as Os from "node:os"
import { type CliOpError, failOp } from "./errors.ts"
import { applyPatch, type PatchSpec } from "./patch.ts"

const TemplateEntrySchema = Schema.Struct({
  name: Schema.String,
  format: Schema.String,
  extension: Schema.String,
  file: Schema.String,
  description: Schema.optional(Schema.String),
  layouts: Schema.String.pipe(Schema.Array, Schema.optional),
  sheets: Schema.String.pipe(Schema.Array, Schema.optional),
  addedAt: Schema.String
})

export type TemplateEntry = typeof TemplateEntrySchema.Type

const RegistrySchema = Schema.Struct({
  templates: Schema.Record(Schema.String, TemplateEntrySchema)
})

const RegistryJsonSchema = Schema.fromJsonString(RegistrySchema, { space: 2 })

type Registry = typeof RegistrySchema.Type

const validTemplateName = /^[a-zA-Z0-9][a-zA-Z0-9._-]{0,63}$/

const supportedTemplateFormats: ReadonlyArray<Detect.FormatId> = [
  "potx",
  "pptx",
  "pptm",
  "dotx",
  "docx",
  "docm",
  "xltx",
  "xlsx",
  "xlsm"
]

export const defaultRegistryDir: Effect.Effect<string, never, Path.Path> = Effect.gen(function*() {
  const pathApi = yield* Path.Path
  const fromEnv = yield* Config.option(Config.String("OFFICE_TEMPLATES_DIR")).pipe(
    Effect.orElseSucceed(() => Option.none<string>())
  )
  if (Option.isSome(fromEnv) && fromEnv.value.length > 0) return pathApi.resolve(fromEnv.value)
  const xdg = yield* Config.option(Config.String("XDG_CONFIG_HOME")).pipe(
    Effect.orElseSucceed(() => Option.none<string>())
  )
  const base = Option.isSome(xdg) && xdg.value.length > 0 ? xdg.value : pathApi.join(Os.homedir(), ".config")
  return pathApi.join(base, "effect-office", "templates")
})

const manifestPath = (pathApi: Path.Path, dir: string): string => pathApi.join(dir, "registry.json")

const readRegistry = (
  dir: string
): Effect.Effect<Registry, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const file = manifestPath(pathApi, dir)
    const exists = yield* fs.exists(file).pipe(Effect.orElseSucceed(() => false))
    if (!exists) return { templates: {} }
    const raw = yield* fs.readFileString(file).pipe(
      Effect.mapError((err) => failOp(`Could not read template registry: ${String(err)}`))
    )
    return yield* Schema.decodeEffect(RegistryJsonSchema)(raw).pipe(
      Effect.mapError((err) => failOp(`Corrupted template registry at ${file}: ${String(err)}`))
    )
  })

const writeRegistry = (
  dir: string,
  registry: Registry
): Effect.Effect<void, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    yield* fs.makeDirectory(dir, { recursive: true }).pipe(
      Effect.mapError((err) => failOp(`Could not create registry directory ${dir}: ${String(err)}`))
    )
    const file = manifestPath(pathApi, dir)
    const encoded = yield* Schema.encodeEffect(RegistryJsonSchema)(registry).pipe(
      Effect.mapError((err) => failOp(`Could not encode template registry: ${String(err)}`))
    )
    yield* fs.writeFileString(file, `${encoded}\n`).pipe(
      Effect.mapError((err) => failOp(`Could not write template registry ${file}: ${String(err)}`))
    )
  })

export const addTemplate = (
  dir: string,
  name: string,
  sourcePath: string,
  description?: string
): Effect.Effect<TemplateEntry, CliOpError | OfficeError.OfficeError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    if (!validTemplateName.test(name)) {
      return yield* failOp(
        `Invalid template name "${name}": use 1–64 ASCII letters, digits, '.', '_', or '-' starting with a letter or digit`
      )
    }
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const bytes = yield* fs.readFile(sourcePath).pipe(
      Effect.mapError((err) => failOp(`Could not read template "${sourcePath}": ${String(err)}`))
    )
    const detectedOpt = yield* Detect.detect(bytes, { filename: sourcePath })
    if (Option.isNone(detectedOpt)) {
      return yield* failOp(`Could not detect format of "${sourcePath}"`)
    }
    const detected = detectedOpt.value
    if (!Arr.contains(supportedTemplateFormats, detected.format)) {
      return yield* failOp(
        `Unsupported template format "${detected.format}"; expected PowerPoint (.potx/.pptx), Word (.dotx/.docx), or Excel (.xltx/.xlsx)`
      )
    }

    let layouts: ReadonlyArray<string> | undefined
    let sheets: ReadonlyArray<string> | undefined
    if (detected.format === "potx" || detected.format === "pptx" || detected.format === "pptm") {
      const deck = yield* Pptx.decode(bytes)
      layouts = Pptx.layouts(deck)
    } else if (detected.format === "dotx" || detected.format === "docx" || detected.format === "docm") {
      yield* Docx.decode(bytes)
    } else {
      const wb = yield* Xlsx.decode(bytes)
      sheets = Xlsx.sheetNames(wb)
    }

    const filesDir = pathApi.join(dir, "files")
    yield* fs.makeDirectory(filesDir, { recursive: true }).pipe(
      Effect.mapError((err) => failOp(`Could not create template storage directory: ${String(err)}`))
    )
    const storedName = `${name}${detected.extension}`
    const storedPath = pathApi.join(filesDir, storedName)
    yield* fs.writeFile(storedPath, bytes).pipe(
      Effect.mapError((err) => failOp(`Could not store template file: ${String(err)}`))
    )

    const now = yield* DateTime.now
    const registry = yield* readRegistry(dir)
    const entry: TemplateEntry = {
      name,
      format: detected.format,
      extension: detected.extension,
      file: pathApi.join("files", storedName),
      ...(description === undefined ? {} : { description }),
      ...(layouts === undefined ? {} : { layouts }),
      ...(sheets === undefined ? {} : { sheets }),
      addedAt: DateTime.formatIso(now)
    }
    const next: Registry = {
      templates: {
        ...registry.templates,
        [name]: entry
      }
    }
    yield* writeRegistry(dir, next)
    return entry
  })

export const listTemplates = (
  dir: string
): Effect.Effect<ReadonlyArray<TemplateEntry>, CliOpError, FileSystem.FileSystem | Path.Path> =>
  readRegistry(dir).pipe(
    Effect.map((reg) =>
      Arr.sort(
        Record.values(reg.templates),
        Order.mapInput(Order.String, (entry: TemplateEntry) => entry.name)
      )
    )
  )

export const resolveTemplate = (
  dir: string,
  name: string
): Effect.Effect<
  { readonly entry: TemplateEntry; readonly filePath: string; readonly bytes: Uint8Array },
  CliOpError,
  FileSystem.FileSystem | Path.Path
> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const registry = yield* readRegistry(dir)
    const entry = registry.templates[name]
    if (entry === undefined) {
      const available = Record.keys(registry.templates)
      return yield* failOp(
        `Template "${name}" not found${
          available.length === 0 ? " (registry is empty)" : `, available: ${Arr.join(", ")(available)}`
        }`
      )
    }
    const filePath = pathApi.join(dir, entry.file)
    const bytes = yield* fs.readFile(filePath).pipe(
      Effect.mapError((err) => failOp(`Could not read stored template "${name}": ${String(err)}`))
    )
    return { entry, filePath, bytes }
  })

export const removeTemplate = (
  dir: string,
  name: string
): Effect.Effect<void, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const registry = yield* readRegistry(dir)
    const entry = registry.templates[name]
    if (entry === undefined) {
      return yield* failOp(`Template "${name}" not found`)
    }
    const filePath = pathApi.join(dir, entry.file)
    yield* fs.remove(filePath).pipe(Effect.ignore)
    const remaining: Record<string, TemplateEntry> = {}
    for (const [k, v] of Record.toEntries(registry.templates)) {
      if (k !== name) remaining[k] = v
    }
    yield* writeRegistry(dir, { templates: remaining })
  })

export const instantiateTemplate = (
  dir: string,
  name: string,
  outPath: string,
  options?: {
    readonly patch?: PatchSpec | undefined
    readonly baseDir?: string | undefined
  }
): Effect.Effect<
  { readonly entry: TemplateEntry; readonly outPath: string; readonly bytes: number },
  CliOpError | OfficeError.OfficeError,
  FileSystem.FileSystem | Path.Path
> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const { bytes: rawBytes, entry } = yield* resolveTemplate(dir, name)

    // Convert template content types (.potx -> .pptx, .dotx -> .docx, .xltx -> .xlsx)
    let outBytes: Uint8Array
    if (entry.format === "potx") {
      const deck = yield* Pptx.decode(rawBytes)
      outBytes = yield* deck.pipe(Pptx.asPresentation, Pptx.encode)
    } else if (entry.format === "dotx") {
      const doc = yield* Docx.decode(rawBytes)
      outBytes = yield* doc.pipe(Docx.asDocument, Docx.encode)
    } else if (entry.format === "xltx") {
      const wb = yield* Xlsx.decode(rawBytes)
      outBytes = yield* wb.pipe(Xlsx.asWorkbook, Xlsx.encode)
    } else {
      outBytes = rawBytes
    }

    if (options?.patch !== undefined && options.patch.ops.length > 0) {
      const patched = yield* applyPatch(outBytes, options.patch, {
        filename: outPath,
        baseDir: options.baseDir ?? process.cwd()
      })
      outBytes = patched.bytes
    }

    const parentDir = pathApi.dirname(pathApi.resolve(outPath))
    yield* fs.makeDirectory(parentDir, { recursive: true }).pipe(
      Effect.mapError((err) => failOp(`Could not create output directory ${parentDir}: ${String(err)}`))
    )
    yield* fs.writeFile(outPath, outBytes).pipe(
      Effect.mapError((err) => failOp(`Could not write output file ${outPath}: ${String(err)}`))
    )
    return { entry, outPath, bytes: outBytes.byteLength }
  })
