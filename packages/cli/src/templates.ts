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
import * as Str from "effect/String"
import * as Os from "node:os"
import { type CliOpError, failOp } from "./errors.ts"
import { writeFileAtomic, writeTextAtomic } from "./fsUtil.ts"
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

const supportedExtensions: ReadonlyArray<string> = [
  ".potx",
  ".pptx",
  ".pptm",
  ".dotx",
  ".docx",
  ".docm",
  ".xltx",
  ".xlsx",
  ".xlsm"
]

const assertValidName = (name: string): Effect.Effect<void, CliOpError> =>
  validTemplateName.test(name)
    ? Effect.void
    : Effect.fail(
      failOp(
        `Invalid template name "${name}": use 1–64 ASCII letters, digits, '.', '_', or '-' starting with a letter or digit`
      )
    )

/**
 * Validates that a manifest `entry.file` matches `files/<name><ext>` AND that
 * neither `dir/files` nor the stored file is a symlink escaping `dir/files`.
 */
const resolveContainedTemplatePath = (
  fs: FileSystem.FileSystem,
  pathApi: Path.Path,
  dir: string,
  name: string,
  entry: TemplateEntry
): Effect.Effect<string, CliOpError> =>
  Effect.gen(function*() {
    if (!validTemplateName.test(name) || !Arr.contains(supportedExtensions, entry.extension)) {
      return yield* failOp(`Refusing invalid template manifest entry for "${name}"`)
    }
    const expectedRel = `files/${name}${entry.extension}`
    const normalizedRel = Str.replace(/\\/g, "/")(entry.file)
    if (normalizedRel !== expectedRel) {
      return yield* failOp(`Refusing unsafe template path "${entry.file}" for "${name}" (expected "${expectedRel}")`)
    }
    const filesRoot = pathApi.resolve(dir, "files")
    const resolved = pathApi.resolve(dir, expectedRel)
    const prefix = Str.endsWith(pathApi.sep)(filesRoot) ? filesRoot : `${filesRoot}${pathApi.sep}`
    if (!Str.startsWith(prefix)(resolved)) {
      return yield* failOp(`Refusing template path outside registry: "${entry.file}"`)
    }

    const realDir = yield* fs.realPath(dir).pipe(
      Effect.mapError((err) => failOp(`Could not resolve template registry directory "${dir}": ${String(err)}`))
    )
    const filesStat = yield* fs.lstat(filesRoot).pipe(
      Effect.mapError((err) => failOp(`Could not inspect template storage directory for "${name}": ${String(err)}`))
    )
    if (filesStat.type === "SymbolicLink" || filesStat.type !== "Directory") {
      return yield* failOp(`Refusing symlinked or non-directory template storage at "${filesRoot}"`)
    }
    const realFilesRoot = yield* fs.realPath(filesRoot).pipe(
      Effect.mapError((err) => failOp(`Could not resolve template storage directory: ${String(err)}`))
    )
    const expectedRealFilesRoot = pathApi.join(realDir, "files")
    if (realFilesRoot !== expectedRealFilesRoot) {
      return yield* failOp(`Refusing template storage directory outside registry: "${filesRoot}"`)
    }

    const fileStat = yield* fs.lstat(resolved).pipe(
      Effect.mapError((err) => failOp(`Could not inspect stored template "${name}": ${String(err)}`))
    )
    if (fileStat.type === "SymbolicLink" || fileStat.type !== "File") {
      return yield* failOp(`Refusing symlinked or non-file stored template "${entry.file}"`)
    }
    const realResolved = yield* fs.realPath(resolved).pipe(
      Effect.mapError((err) => failOp(`Could not resolve stored template "${name}": ${String(err)}`))
    )
    const realFilesPrefix = Str.endsWith(pathApi.sep)(realFilesRoot)
      ? realFilesRoot
      : `${realFilesRoot}${pathApi.sep}`
    if (!Str.startsWith(realFilesPrefix)(realResolved)) {
      return yield* failOp(`Refusing stored template path escaping registry: "${entry.file}"`)
    }
    return realResolved
  })

/** Verifies `dir/files` and the destination file path are not symlinks before writing. */
const assertSafeStorageTarget = (
  fs: FileSystem.FileSystem,
  pathApi: Path.Path,
  dir: string,
  targetPath: string
): Effect.Effect<void, CliOpError> =>
  Effect.gen(function*() {
    const filesRoot = pathApi.resolve(dir, "files")
    const filesStat = yield* fs.lstat(filesRoot).pipe(Effect.option)
    if (Option.isSome(filesStat)) {
      if (filesStat.value.type === "SymbolicLink" || filesStat.value.type !== "Directory") {
        return yield* failOp(`Refusing symlinked or non-directory template storage at "${filesRoot}"`)
      }
      const realDir = yield* fs.realPath(dir).pipe(
        Effect.mapError((err) => failOp(`Could not resolve template registry directory: ${String(err)}`))
      )
      const realFilesRoot = yield* fs.realPath(filesRoot).pipe(
        Effect.mapError((err) => failOp(`Could not resolve template storage directory: ${String(err)}`))
      )
      if (realFilesRoot !== pathApi.join(realDir, "files")) {
        return yield* failOp(`Refusing template storage directory outside registry: "${filesRoot}"`)
      }
    }
    const targetStat = yield* fs.lstat(targetPath).pipe(Effect.option)
    if (Option.isSome(targetStat) && targetStat.value.type === "SymbolicLink") {
      return yield* failOp(`Refusing to overwrite symlinked template file "${targetPath}"`)
    }
  })

const instantiatedFormatOf = (format: string): string => {
  if (format === "potx") return "pptx"
  if (format === "dotx") return "docx"
  if (format === "xltx") return "xlsx"
  return format
}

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

/** Refuses symlinked or non-file `registry.json` manifests so metadata writes stay inside `dir`. */
const assertSafeManifestPath = (
  fs: FileSystem.FileSystem,
  pathApi: Path.Path,
  dir: string
): Effect.Effect<string, CliOpError> =>
  Effect.gen(function*() {
    const file = manifestPath(pathApi, dir)
    const st = yield* fs.lstat(file).pipe(Effect.option)
    if (Option.isSome(st)) {
      if (st.value.type === "SymbolicLink" || st.value.type !== "File") {
        return yield* failOp(`Refusing symlinked or non-file template manifest at "${file}"`)
      }
      const realDir = yield* fs.realPath(dir).pipe(
        Effect.mapError((err) => failOp(`Could not resolve template registry directory "${dir}": ${String(err)}`))
      )
      const realFile = yield* fs.realPath(file).pipe(
        Effect.mapError((err) => failOp(`Could not resolve template manifest "${file}": ${String(err)}`))
      )
      if (realFile !== pathApi.join(realDir, "registry.json")) {
        return yield* failOp(`Refusing template manifest outside registry: "${file}"`)
      }
    }
    return file
  })

const readRegistry = (
  dir: string
): Effect.Effect<Registry, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const file = yield* assertSafeManifestPath(fs, pathApi, dir)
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
    const file = yield* assertSafeManifestPath(fs, pathApi, dir)
    const encoded = yield* Schema.encodeEffect(RegistryJsonSchema)(registry).pipe(
      Effect.mapError((err) => failOp(`Could not encode template registry: ${String(err)}`))
    )
    yield* writeTextAtomic(file, `${encoded}\n`, { followSymlinks: false })
  })

export const addTemplate = (
  dir: string,
  name: string,
  sourcePath: string,
  description?: string
): Effect.Effect<TemplateEntry, CliOpError | OfficeError.OfficeError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    yield* assertValidName(name)
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    // Validate existing registry before modifying any files on disk
    const registry = yield* readRegistry(dir)
    const previousOpt = Record.get(registry.templates, name)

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
        `Unsupported template format "${detected.format}"; expected PowerPoint (.potx/.pptx/.pptm), Word (.dotx/.docx/.docm), or Excel (.xltx/.xlsx/.xlsm)`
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

    const storedRel = `files/${name}${detected.extension}`
    const storedPath = pathApi.resolve(dir, storedRel)
    yield* assertSafeStorageTarget(fs, pathApi, dir, storedPath)
    yield* writeFileAtomic(storedPath, bytes, { followSymlinks: false })

    const now = yield* DateTime.now
    const entry: TemplateEntry = {
      name,
      format: detected.format,
      extension: detected.extension,
      file: storedRel,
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

    // Clean up stale file when replacing a template with a different extension
    if (Option.isSome(previousOpt) && previousOpt.value.file !== storedRel) {
      const prevPath = yield* resolveContainedTemplatePath(fs, pathApi, dir, name, previousOpt.value).pipe(
        Effect.option
      )
      if (Option.isSome(prevPath)) {
        yield* fs.remove(prevPath.value).pipe(Effect.ignore)
      }
    }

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
    yield* assertValidName(name)
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const registry = yield* readRegistry(dir)
    const entryOpt = Record.get(registry.templates, name)
    if (Option.isNone(entryOpt)) {
      const available = Record.keys(registry.templates)
      return yield* failOp(
        `Template "${name}" not found${
          available.length === 0 ? " (registry is empty)" : `, available: ${Arr.join(", ")(available)}`
        }`
      )
    }
    const entry = entryOpt.value
    const filePath = yield* resolveContainedTemplatePath(fs, pathApi, dir, name, entry)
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
    yield* assertValidName(name)
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const registry = yield* readRegistry(dir)
    const entryOpt = Record.get(registry.templates, name)
    if (Option.isNone(entryOpt)) {
      return yield* failOp(`Template "${name}" not found`)
    }
    // Only delete the stored file when it is verified to live safely inside dir/files/.
    // Always remove the manifest entry so broken or tampered entries can be cleaned up.
    const safeFilePath = yield* resolveContainedTemplatePath(fs, pathApi, dir, name, entryOpt.value).pipe(
      Effect.option
    )
    const remaining: Record<string, TemplateEntry> = {}
    for (const [k, v] of Record.toEntries(registry.templates)) {
      if (k !== name) remaining[k] = v
    }
    yield* writeRegistry(dir, { templates: remaining })
    if (Option.isSome(safeFilePath)) {
      yield* fs.remove(safeFilePath.value).pipe(Effect.ignore)
    }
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
        filename: entry.file,
        baseDir: options.baseDir ?? process.cwd()
      })
      outBytes = patched.bytes
    }

    // Validate output extension against the final format AFTER template conversion and patching
    // (so e.g. an .xlsm template patched with `asWorkbook` validates against `xlsx`, not `xlsm`).
    const outExtFormat = Detect.fromExtension(outPath)
    if (Option.isSome(outExtFormat)) {
      const finalDetected = yield* Detect.detect(outBytes)
      const actualFormat = Option.isSome(finalDetected)
        ? finalDetected.value.format
        : instantiatedFormatOf(entry.format)
      if (outExtFormat.value.format !== actualFormat) {
        return yield* failOp(
          `Output extension "${outExtFormat.value.extension}" does not match output format "${actualFormat}" for template "${name}" (${entry.format})`
        )
      }
    }

    yield* writeFileAtomic(outPath, outBytes)
    return { entry, outPath, bytes: outBytes.byteLength }
  })
