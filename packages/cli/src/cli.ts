import {
  Bitmap,
  Convert,
  Detect,
  Document,
  Docx,
  Eml,
  Ical,
  Markdown,
  Mbox,
  Odp,
  Ods,
  Odt,
  Pdf,
  Pptx,
  Vcard,
  Xlsx
} from "@jpowersdev/effect-office"
import * as Arr from "effect/Array"
import * as Argument from "effect/cli/Argument"
import * as Command from "effect/cli/Command"
import * as Flag from "effect/cli/Flag"
import * as Console from "effect/Console"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Option from "effect/Option"
import * as Path from "effect/Path"
import * as ChildProcess from "effect/process/ChildProcess"
import * as ChildProcessSpawner from "effect/process/ChildProcessSpawner"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as Os from "node:os"
import { pathToFileURL } from "node:url"
import { diffBytes } from "./diff.ts"
import { type CliOpError, CliSilentFailure, failOp } from "./errors.ts"
import { resolveWriteTarget, writeFileAtomic } from "./fsUtil.ts"
import { formatDetect, formatInspection, formatJson, inspectBytes, stripSingleTrailingNewline } from "./inspect.ts"
import { applyPatch, decodePatchJson } from "./patch.ts"
import {
  addTemplate,
  defaultRegistryDir,
  instantiateTemplate,
  listTemplates,
  removeTemplate,
  resolveTemplate
} from "./templates.ts"

const readInputFile = (filePath: string) =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    return yield* fs.readFile(filePath).pipe(
      Effect.mapError((err) => failOp(`Could not read "${filePath}": ${String(err)}`))
    )
  })

const trySync = <A>(thunk: () => A): Effect.Effect<A, ReturnType<typeof failOp>> =>
  Effect.try({
    try: thunk,
    catch: (cause) => failOp(cause instanceof Error ? cause.message : String(cause))
  })

const readStdinText = (): Effect.Effect<string, ReturnType<typeof failOp>> =>
  Effect.callback((resume) => {
    const chunks: Array<Buffer> = []
    const onData = (chunk: Buffer | string) => {
      chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk))
    }
    const onEnd = () => {
      cleanup()
      resume(Effect.succeed(Buffer.concat(chunks).toString("utf8")))
    }
    const onError = (err: Error) => {
      cleanup()
      resume(Effect.fail(failOp(`Could not read stdin: ${err.message}`)))
    }
    const cleanup = () => {
      process.stdin.off("data", onData)
      process.stdin.off("end", onEnd)
      process.stdin.off("error", onError)
    }
    process.stdin.on("data", onData)
    process.stdin.once("end", onEnd)
    process.stdin.once("error", onError)
    return Effect.sync(cleanup)
  })

const resolveTargetPath = (
  file: string,
  output: Option.Option<string>,
  inPlace: boolean
): Effect.Effect<string, ReturnType<typeof failOp>> => {
  if (Option.isSome(output) && inPlace) {
    return Effect.fail(failOp("Cannot specify both --output and --in-place"))
  }
  if (Option.isSome(output)) return Effect.succeed(output.value)
  if (inPlace) return Effect.succeed(file)
  return Effect.fail(failOp("Specify --output <path> or --in-place"))
}

const inferOutputFormat = (
  outputPath: string,
  explicit: Option.Option<Convert.DocumentOutputFormat>
): Effect.Effect<Convert.DocumentOutputFormat, ReturnType<typeof failOp>> => {
  if (Option.isSome(explicit)) return Effect.succeed(explicit.value)
  const ext = Detect.fromExtension(outputPath)
  if (Option.isSome(ext)) {
    const f = ext.value.format
    if (f === "markdown" || f === "html" || f === "docx" || f === "odt" || f === "epub" || f === "pdf") {
      return Effect.succeed(f)
    }
  }
  return Effect.fail(
    failOp(`Could not infer output format from "${outputPath}"; pass --to (markdown|html|docx|odt|epub|pdf)`)
  )
}

// -- detect -----------------------------------------------------------------

const detectCommand = Command.make("detect", {
  file: Argument.String("file").pipe(Argument.withDescription("Path to the file to inspect")),
  json: Flag.Boolean("json").pipe(Flag.withDefault(false), Flag.withDescription("Emit JSON output"))
}, ({ file, json }) =>
  Effect.gen(function*() {
    const bytes = yield* readInputFile(file)
    const found = yield* Detect.detect(bytes, { filename: file })
    if (Option.isNone(found)) {
      if (json) {
        yield* Console.log(Str.trimEnd(formatJson({ format: null, mimeType: null, extension: null })))
      } else {
        yield* Console.error(`Unknown format: ${file}`)
      }
      return yield* CliSilentFailure.make({ code: 1 })
    }
    yield* Console.log(Str.trimEnd(formatDetect(found.value, json)))
  })).pipe(Command.withDescription("Sniff file format, MIME type, and canonical extension"))

// -- inspect ----------------------------------------------------------------

const inspectCommand = Command.make("inspect", {
  file: Argument.String("file").pipe(Argument.withDescription("Path to the file to inspect")),
  password: Flag.String("password").pipe(Flag.optional, Flag.withDescription("Password for encrypted PDFs")),
  json: Flag.Boolean("json").pipe(Flag.withDefault(false), Flag.withDescription("Emit JSON output"))
}, ({ file, json, password }) =>
  Effect.gen(function*() {
    const bytes = yield* readInputFile(file)
    const summary = yield* inspectBytes(bytes, {
      filename: file,
      password: Option.getOrUndefined(password)
    })
    yield* Console.log(json ? Str.trimEnd(formatJson(summary)) : formatInspection(summary))
  })).pipe(Command.withDescription("Inspect structure, metadata, sheets, layouts/placeholders, or form fields"))

// -- read -------------------------------------------------------------------

const readCommand = Command.make("read", {
  file: Argument.String("file").pipe(Argument.withDescription("Path to the file to read")),
  format: Flag.Literals("format", ["md", "markdown", "html", "text", "json", "csv"]).pipe(
    Flag.withDefault("md"),
    Flag.withDescription("Output format: md, html, text, json, or csv (for spreadsheets)")
  ),
  sheet: Flag.String("sheet").pipe(Flag.optional, Flag.withDescription("Worksheet name for .xlsx or .ods files")),
  password: Flag.String("password").pipe(Flag.optional, Flag.withDescription("Password for encrypted PDFs")),
  limit: Flag.Int("limit").pipe(Flag.optional, Flag.withDescription("Max entries to emit for mbox/ics/vcf"))
}, ({ file, format, limit, password, sheet }) =>
  Effect.gen(function*() {
    const bytes = yield* readInputFile(file)
    const detectedOpt = yield* Detect.detect(bytes, { filename: file })
    if (Option.isNone(detectedOpt)) {
      return yield* failOp(`Could not detect format of "${file}"`)
    }
    const fmt = detectedOpt.value.format
    const maxItems = Option.getOrUndefined(limit)
    if (maxItems !== undefined && maxItems < 0) {
      return yield* failOp(`--limit must be a non-negative integer, got ${maxItems}`)
    }
    const sheetName = Option.getOrUndefined(sheet)
    const pw = Option.getOrUndefined(password)

    if (fmt === "xlsx" || fmt === "xltx" || fmt === "xlsm") {
      if (format === "csv" || format === "json") {
        const wb = yield* Xlsx.decode(bytes)
        const target = sheetName ?? Xlsx.sheetNames(wb)[0]
        if (target === undefined) return yield* failOp("Workbook has no worksheets")
        if (format === "csv") {
          const csv = yield* Xlsx.toCsv(wb, target)
          yield* Console.log(stripSingleTrailingNewline(csv))
          return
        }
        const rows = yield* trySync(() => Xlsx.rows(wb, target))
        yield* Console.log(Str.trimEnd(formatJson({ sheet: target, rows })))
        return
      }
    }

    if (fmt === "ods") {
      if (format === "csv" || format === "json") {
        const wb = yield* Ods.decode(bytes)
        const target = sheetName ?? Ods.sheetNames(wb)[0]
        if (target === undefined) return yield* failOp("Workbook has no worksheets")
        if (format === "csv") {
          const csv = yield* Ods.toCsv(wb, target)
          yield* Console.log(stripSingleTrailingNewline(csv))
          return
        }
        const rows = yield* trySync(() => Ods.rows(wb, target))
        yield* Console.log(Str.trimEnd(formatJson({ sheet: target, rows })))
        return
      }
    }

    if (format === "csv") {
      return yield* failOp(`--format csv is only supported for spreadsheets (.xlsx, .ods), got "${fmt}"`)
    }

    if (fmt === "ics") {
      const cal = yield* Ical.decode(bytes)
      const all = Ical.events(cal)
      const items = maxItems === undefined ? all : Arr.take(all, maxItems)
      if (format === "json") {
        yield* Console.log(Str.trimEnd(formatJson(items)))
      } else {
        yield* Console.log(
          Arr.join("\n")(
            Arr.map(
              items,
              (e) =>
                `- ${e.summary} (${e.start?.toString() ?? ""}${e.end === undefined ? "" : ` -> ${e.end.toString()}`})`
            )
          )
        )
      }
      return
    }

    if (fmt === "vcf") {
      const book = yield* Vcard.decode(bytes)
      const all = Vcard.contacts(book)
      const items = maxItems === undefined ? all : Arr.take(all, maxItems)
      if (format === "json") {
        yield* Console.log(Str.trimEnd(formatJson(items)))
      } else {
        yield* Console.log(
          Arr.join("\n")(
            Arr.map(items, (c) => `- ${c.fullName}${c.organization === undefined ? "" : ` (${c.organization})`}`)
          )
        )
      }
      return
    }

    if (fmt === "mbox") {
      const stream = maxItems === undefined ? Mbox.decode(bytes) : Mbox.decode(bytes).pipe(Stream.take(maxItems))
      const items = yield* Stream.runCollect(stream)
      if (format === "json") {
        yield* Console.log(
          Str.trimEnd(
            formatJson(
              Arr.map(items, (e) => ({
                from: Eml.from(e.email),
                to: Eml.to(e.email),
                subject: Eml.subject(e.email),
                text: Eml.text(e.email)
              }))
            )
          )
        )
      } else {
        yield* Console.log(
          Arr.join("\n\n---\n\n")(
            Arr.map(
              items,
              (e) =>
                `From: ${Eml.from(e.email) ?? ""}\nSubject: ${Eml.subject(e.email) ?? ""}\n\n${Eml.text(e.email) ?? ""}`
            )
          )
        )
      }
      return
    }

    const doc = yield* Convert.decodeDocument(bytes, {
      filename: file,
      sheet: sheetName,
      password: pw
    })
    if (format === "json") {
      yield* doc.pipe(formatJson, Str.trimEnd, Console.log)
    } else if (format === "text") {
      yield* doc.pipe(Document.plainText, Console.log)
    } else if (format === "html") {
      yield* Console.log(Convert.documentToHtml(doc))
    } else {
      yield* Console.log(doc.pipe(Convert.documentToMarkdown, Markdown.encodeString, Str.trimEnd))
    }
  })).pipe(Command.withDescription("Extract readable Markdown, HTML, plain text, CSV, or JSON from a file"))

// -- convert ----------------------------------------------------------------

const convertCommand = Command.make("convert", {
  input: Argument.String("input").pipe(Argument.withDescription("Input file path")),
  output: Argument.String("output").pipe(Argument.withDescription("Output file path")),
  to: Flag.Literals("to", ["markdown", "html", "docx", "odt", "epub", "pdf"]).pipe(
    Flag.optional,
    Flag.withDescription("Explicit target format (inferred from output extension when omitted)")
  ),
  sheet: Flag.String("sheet").pipe(Flag.optional, Flag.withDescription("Worksheet name for .xlsx or .ods input")),
  password: Flag.String("password").pipe(Flag.optional, Flag.withDescription("Password for encrypted PDF input")),
  styled: Flag.Boolean("styled").pipe(Flag.withDefault(false), Flag.withDescription("Inline email-safe HTML styles")),
  standalone: Flag.Boolean("standalone").pipe(
    Flag.withDefault(false),
    Flag.withDescription("Emit standalone <!doctype html> document")
  ),
  title: Flag.String("title").pipe(Flag.optional, Flag.withDescription("Document title override (HTML/EPUB)")),
  author: Flag.String("author").pipe(Flag.optional, Flag.withDescription("Author override (EPUB)"))
}, ({ author, input, output, password, sheet, standalone, styled, title, to }) =>
  Effect.gen(function*() {
    const target = yield* inferOutputFormat(output, to)
    const bytes = yield* readInputFile(input)
    const outBytes = yield* Convert.convert(bytes, target, {
      filename: input,
      sheet: Option.getOrUndefined(sheet),
      password: Option.getOrUndefined(password),
      html: {
        styled,
        standalone,
        title: Option.getOrUndefined(title)
      },
      epub: {
        title: Option.getOrUndefined(title),
        author: Option.getOrUndefined(author)
      }
    })
    yield* writeFileAtomic(output, outBytes)
    yield* Console.log(`Converted ${input} -> ${output} (${target}, ${outBytes.byteLength} bytes)`)
  })).pipe(Command.withDescription("Convert a document between supported formats via the Document IR"))

// -- render -----------------------------------------------------------------

/** Reads a list of pages such as `1,3-5`. */
const parsePages = (text: string): Effect.Effect<ReadonlyArray<number>, ReturnType<typeof failOp>> =>
  Effect.gen(function*() {
    const pages: Array<number> = []
    for (const part of Str.split(",")(text)) {
      const range = /^\s*([1-9]\d{0,5})(?:\s*-\s*([1-9]\d{0,5}))?\s*$/.exec(part)
      const first = Number(range?.[1])
      const last = Number(range?.[2] ?? range?.[1])
      if (range === null || last < first) return yield* failOp(`Invalid page list "${text}"; use one such as 1,3-5`)
      for (let page = first; page <= last; page++) pages.push(page)
    }
    return pages
  })

const renderCommand = Command.make("render", {
  file: Argument.String("file").pipe(Argument.withDescription("PDF, PPTX, or ODP file path")),
  output: Argument.String("output").pipe(
    Argument.withDescription(
      "Output .png/.jpg (PDF) or .svg (PPTX/ODP) path; several pages/slides get their number before the extension"
    )
  ),
  pages: Flag.String("pages").pipe(
    Flag.optional,
    Flag.withDescription("Pages or slides to draw, such as 1,3-5 (default: all)")
  ),
  dpi: Flag.Finite("dpi").pipe(Flag.optional, Flag.withDescription("Pixels per inch for PDF (default: 150)")),
  width: Flag.Int("width").pipe(Flag.optional, Flag.withDescription("Fit PDF pages in this many pixels across")),
  height: Flag.Int("height").pipe(Flag.optional, Flag.withDescription("Fit PDF pages in this many pixels down")),
  quality: Flag.Int("quality").pipe(Flag.optional, Flag.withDescription("JPEG quality from 1 to 100 (default: 85)")),
  password: Flag.String("password").pipe(Flag.optional, Flag.withDescription("Password for encrypted PDF input"))
}, ({ dpi, file, height, output, pages, password, quality, width }) =>
  Effect.gen(function*() {
    const bytes = yield* readInputFile(file)
    const detectedOpt = yield* Detect.detect(bytes, { filename: file })
    const format = Option.isSome(detectedOpt) ? detectedOpt.value.format : undefined
    if (format === "pptx" || format === "odp") {
      const extension = /\.svg$/i.exec(output)?.[0]
      if (extension === undefined) {
        return yield* failOp(`Output "${output}" must end in .svg for ${Str.toUpperCase(format)} input`)
      }
      const stem = Str.slice(0, -extension.length)(output)
      if (format === "pptx") {
        const deck = yield* Pptx.decode(bytes)
        const slides = Pptx.nodes(deck)
        const wanted = Option.isSome(pages) ? yield* parsePages(pages.value) : Arr.map(slides, (_, i) => i + 1)
        for (const n of wanted) {
          if (n > slides.length) {
            return yield* failOp(
              `Slide ${n} is out of range (presentation has ${slides.length} slide${slides.length === 1 ? "" : "s"})`
            )
          }
        }
        const encoder = new TextEncoder()
        for (const n of wanted) {
          const drawn = yield* Pptx.svg(deck, slides[n - 1]!)
          const target = wanted.length === 1 ? output : `${stem}-${n}${extension}`
          yield* writeFileAtomic(target, encoder.encode(drawn.svg))
          yield* Console.log(`Drew slide ${n} -> ${target} (${drawn.width} × ${drawn.height})`)
          for (const problem of drawn.problems) yield* Console.error(`Slide ${n}: could not draw ${problem}`)
        }
      } else {
        const deck = yield* Odp.decode(bytes)
        const slides = Odp.nodes(deck)
        const wanted = Option.isSome(pages) ? yield* parsePages(pages.value) : Arr.map(slides, (_, i) => i + 1)
        for (const n of wanted) {
          if (n > slides.length) {
            return yield* failOp(
              `Slide ${n} is out of range (presentation has ${slides.length} slide${slides.length === 1 ? "" : "s"})`
            )
          }
        }
        const encoder = new TextEncoder()
        for (const n of wanted) {
          const drawn = yield* Odp.svg(deck, slides[n - 1]!)
          const target = wanted.length === 1 ? output : `${stem}-${n}${extension}`
          yield* writeFileAtomic(target, encoder.encode(drawn.svg))
          yield* Console.log(`Drew slide ${n} -> ${target} (${drawn.width} × ${drawn.height})`)
          for (const problem of drawn.problems) yield* Console.error(`Slide ${n}: could not draw ${problem}`)
        }
      }
      return
    }
    if (format !== undefined && format !== "pdf") {
      return yield* failOp(`render supports PDF (.png/.jpg) and PPTX/ODP (.svg), got ${format}`)
    }
    const extension = /\.(png|jpe?g)$/i.exec(output)?.[0]
    if (extension === undefined) return yield* failOp(`Output "${output}" must end in .png or .jpg`)
    const jpeg = Str.toLowerCase(extension) !== ".png"
    const doc = yield* Pdf.decode(bytes, { password: Option.getOrUndefined(password) })
    const wanted = Option.isSome(pages) ? yield* parsePages(pages.value) : doc.pipe(Pdf.pages, Arr.map((_, i) => i + 1))
    const stem = Str.slice(0, -extension.length)(output)
    yield* Pdf.render(doc, {
      pages: wanted,
      dpi: Option.getOrUndefined(dpi),
      width: Option.getOrUndefined(width),
      height: Option.getOrUndefined(height)
    }).pipe(Stream.runForEach((page) =>
      Effect.gen(function*() {
        const image = yield* (jpeg
          ? Bitmap.encodeJpeg(page, { quality: Option.getOrUndefined(quality) })
          : Bitmap.encodePng(page))
        const path = wanted.length === 1 ? output : `${stem}-${page.page}${extension}`
        yield* writeFileAtomic(path, image)
        yield* Console.log(`Drew page ${page.page} -> ${path} (${page.width} × ${page.height})`)
        for (const problem of page.problems) yield* Console.error(`Page ${page.page}: could not draw ${problem}`)
      })
    ))
  })).pipe(Command.withDescription("Draw PDF pages as PNG/JPEG or PPTX/ODP slides as SVG"))

// -- replace ----------------------------------------------------------------

const replaceCommand = Command.make("replace", {
  file: Argument.String("file").pipe(Argument.withDescription("Input file path")),
  search: Argument.String("search").pipe(Argument.withDescription("Exact text to search for")),
  replacement: Argument.String("replacement").pipe(Argument.withDescription("Replacement text")),
  output: Flag.String("output").pipe(
    Flag.withAlias("o"),
    Flag.optional,
    Flag.withDescription("Output file path (mutually exclusive with --in-place)")
  ),
  inPlace: Flag.Boolean("in-place").pipe(
    Flag.withAlias("i"),
    Flag.withDefault(false),
    Flag.withDescription("Atomically overwrite the input file in place")
  )
}, ({ file, inPlace, output, replacement, search }) =>
  Effect.gen(function*() {
    const targetPath = yield* resolveTargetPath(file, output, inPlace)
    const bytes = yield* readInputFile(file)
    const detectedOpt = yield* Detect.detect(bytes, { filename: file })
    if (Option.isNone(detectedOpt)) {
      return yield* failOp(`Could not detect format of "${file}"`)
    }
    const fmt = detectedOpt.value.format
    let outBytes: Uint8Array
    switch (fmt) {
      case "docx":
      case "dotx":
      case "docm": {
        const doc = yield* Docx.decode(bytes)
        outBytes = yield* doc.pipe(Docx.replaceText(search, replacement), Docx.encode)
        break
      }
      case "pptx":
      case "potx":
      case "pptm": {
        const deck = yield* Pptx.decode(bytes)
        outBytes = yield* deck.pipe(Pptx.replaceText(search, replacement), Pptx.encode)
        break
      }
      case "odt": {
        const doc = yield* Odt.decode(bytes)
        outBytes = yield* doc.pipe(Odt.replaceText(search, replacement), Odt.encode)
        break
      }
      case "odp": {
        const deck = yield* Odp.decode(bytes)
        outBytes = yield* deck.pipe(Odp.replaceText(search, replacement), Odp.encode)
        break
      }
      case "eml": {
        const email = yield* Eml.decode(bytes)
        outBytes = yield* email.pipe(Eml.replaceText(search, replacement), Eml.encode)
        break
      }
      default:
        return yield* failOp(`replaceText is not supported for format "${fmt}"`)
    }
    yield* writeFileAtomic(targetPath, outBytes)
    yield* Console.log(`Updated ${targetPath} (${outBytes.byteLength} bytes)`)
  })).pipe(
    Command.withDescription("Replace text across runs while preserving formatting (.docx, .pptx, .odt, .odp, .eml)")
  )

// -- patch ------------------------------------------------------------------

const isSameFileTarget = (
  sourcePath: string,
  targetPath: string
): Effect.Effect<boolean, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    // Resolve both paths using the exact same OS-ordered symlink resolution that
    // `writeFileAtomic` uses, then compare both resolved paths and `(dev, ino)`
    // (to also catch hard links and case-insensitive filesystem aliases).
    const srcTarget = yield* resolveWriteTarget(sourcePath)
    const dstTarget = yield* resolveWriteTarget(targetPath)
    if (srcTarget === dstTarget) return true

    const srcStat = yield* fs.stat(srcTarget).pipe(Effect.option)
    const dstStat = yield* fs.stat(dstTarget).pipe(Effect.option)
    if (
      Option.isSome(srcStat) &&
      Option.isSome(dstStat) &&
      srcStat.value.dev === dstStat.value.dev &&
      Option.isSome(srcStat.value.ino) &&
      Option.isSome(dstStat.value.ino) &&
      srcStat.value.ino.value === dstStat.value.ino.value
    ) {
      return true
    }

    return false
  })

const patchCommand = Command.make("patch", {
  file: Argument.String("file").pipe(Argument.withDescription("Input file path")),
  spec: Flag.String("spec").pipe(
    Flag.withAlias("s"),
    Flag.withDescription("Path to a JSON patch file, or '-' to read JSON from stdin")
  ),
  output: Flag.String("output").pipe(
    Flag.withAlias("o"),
    Flag.optional,
    Flag.withDescription("Output file path (mutually exclusive with --in-place)")
  ),
  inPlace: Flag.Boolean("in-place").pipe(
    Flag.withAlias("i"),
    Flag.withDefault(false),
    Flag.withDescription("Atomically overwrite the input file in place")
  ),
  password: Flag.String("password").pipe(Flag.optional, Flag.withDescription("Password for encrypted PDF input")),
  allowDecrypt: Flag.Boolean("allow-decrypt").pipe(
    Flag.withDefault(false),
    Flag.withDescription("Allow writing an unencrypted PDF copy when patching an encrypted PDF (requires --output)")
  )
}, ({ allowDecrypt, file, inPlace, output, password, spec }) =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const targetPath = yield* resolveTargetPath(file, output, inPlace)
    const isSameFile = inPlace || (yield* isSameFileTarget(file, targetPath))
    if (allowDecrypt && isSameFile) {
      return yield* failOp(
        "--allow-decrypt cannot overwrite the input file; pass a separate --output path to keep the encrypted original intact"
      )
    }
    const rawJson = spec === "-"
      ? yield* readStdinText()
      : yield* fs.readFileString(spec).pipe(
        Effect.mapError((err) => failOp(`Could not read patch file "${spec}": ${String(err)}`))
      )
    const baseDir = spec === "-" ? process.cwd() : pathApi.dirname(pathApi.resolve(spec))
    const parsedSpec = yield* decodePatchJson(rawJson)
    const bytes = yield* readInputFile(file)
    const result = yield* applyPatch(bytes, parsedSpec, {
      filename: file,
      password: Option.getOrUndefined(password),
      allowDecrypt,
      baseDir
    })
    yield* writeFileAtomic(targetPath, result.bytes)
    yield* Console.log(
      `Applied ${result.applied} op${
        result.applied === 1 ? "" : "s"
      } (${result.format}) -> ${targetPath} (${result.bytes.byteLength} bytes)`
    )
  })).pipe(Command.withDescription("Apply Schema-validated declarative JSON patch operations to a file"))

// -- diff -------------------------------------------------------------------

const diffCommand = Command.make("diff", {
  left: Argument.String("left").pipe(Argument.withDescription("First file path")),
  right: Argument.String("right").pipe(Argument.withDescription("Second file path")),
  sheet: Flag.String("sheet").pipe(Flag.optional, Flag.withDescription("Worksheet name for spreadsheet diffs")),
  password: Flag.String("password").pipe(Flag.optional, Flag.withDescription("Password for encrypted PDFs")),
  json: Flag.Boolean("json").pipe(Flag.withDefault(false), Flag.withDescription("Emit JSON output")),
  exitCode: Flag.Boolean("exit-code").pipe(
    Flag.withDefault(false),
    Flag.withDescription("Exit with code 1 when files differ")
  )
}, ({ exitCode, json, left, password, right, sheet }) =>
  Effect.gen(function*() {
    const leftBytes = yield* readInputFile(left)
    const rightBytes = yield* readInputFile(right)
    const result = yield* diffBytes(leftBytes, rightBytes, {
      leftName: left,
      rightName: right,
      sheet: Option.getOrUndefined(sheet),
      password: Option.getOrUndefined(password)
    })
    if (json) {
      yield* Console.log(Str.trimEnd(formatJson(result)))
    } else if (result.equal) {
      yield* Console.log("No differences.")
    } else {
      yield* Console.log(stripSingleTrailingNewline(result.unified))
    }
    if (exitCode && !result.equal) {
      return yield* CliSilentFailure.make({ code: 1 })
    }
  })).pipe(Command.withDescription("Compare semantic text, formulas, or structured records across two files"))

// -- check ------------------------------------------------------------------

const checkCommand = Command.make("check", {
  file: Argument.String("file").pipe(Argument.withDescription("File to validate")),
  password: Flag.String("password").pipe(Flag.optional, Flag.withDescription("Password for encrypted PDFs")),
  json: Flag.Boolean("json").pipe(Flag.withDefault(false), Flag.withDescription("Emit JSON output"))
}, ({ file, json, password }) =>
  Effect.gen(function*() {
    const checked = yield* readInputFile(file).pipe(
      Effect.flatMap((bytes) =>
        inspectBytes(bytes, {
          filename: file,
          password: Option.getOrUndefined(password)
        })
      ),
      Effect.flatMap((summary) =>
        summary.details.detectOnly === true
          ? Effect.fail(failOp(`Format "${summary.format}" is detect-only and cannot be validated`))
          : Effect.succeed({ ok: true as const, format: summary.format, bytes: summary.bytes })
      ),
      Effect.catch((err) =>
        Effect.succeed({
          ok: false as const,
          error: "message" in err ? err.message : String(err)
        })
      )
    )
    if (json) {
      yield* Console.log(Str.trimEnd(formatJson(checked)))
    } else if (checked.ok) {
      yield* Console.log(`OK (${checked.format}, ${checked.bytes} bytes): ${file}`)
    } else {
      yield* Console.error(`INVALID: ${file}\n${checked.error}`)
    }
    if (!checked.ok) return yield* CliSilentFailure.make({ code: 1 })
  })).pipe(Command.withDescription("Validate that a file can be detected and cleanly decoded"))

// -- template ---------------------------------------------------------------

const templateDirFlag = Flag.String("dir").pipe(
  Flag.optional,
  Flag.withDescription(
    "Template registry directory (defaults to $OFFICE_TEMPLATES_DIR or ~/.config/effect-office/templates)"
  )
)

const resolveRegistryDir = (dirOpt: Option.Option<string>) =>
  Effect.gen(function*() {
    const pathApi = yield* Path.Path
    return Option.isSome(dirOpt) ? pathApi.resolve(dirOpt.value) : yield* defaultRegistryDir
  })

const templateAddCommand = Command.make("add", {
  name: Argument.String("name").pipe(Argument.withDescription("Template identifier (e.g. quarterly-deck)")),
  file: Argument.String("file").pipe(Argument.withDescription("Source template path (.potx, .dotx, .xltx, etc.)")),
  description: Flag.String("description").pipe(Flag.optional, Flag.withDescription("Optional description")),
  dir: templateDirFlag
}, ({ description, dir, file, name }) =>
  Effect.gen(function*() {
    const regDir = yield* resolveRegistryDir(dir)
    const entry = yield* addTemplate(regDir, name, file, Option.getOrUndefined(description))
    yield* Console.log(`Registered template "${entry.name}" (${entry.format})`)
  })).pipe(Command.withDescription("Register a .potx, .dotx, or .xltx template by name"))

const templateListCommand = Command.make("list", {
  dir: templateDirFlag,
  json: Flag.Boolean("json").pipe(Flag.withDefault(false), Flag.withDescription("Emit JSON output"))
}, ({ dir, json }) =>
  Effect.gen(function*() {
    const regDir = yield* resolveRegistryDir(dir)
    const entries = yield* listTemplates(regDir)
    if (json) {
      yield* Console.log(Str.trimEnd(formatJson(entries)))
    } else if (entries.length === 0) {
      yield* Console.log("No templates registered.")
    } else {
      yield* Console.log(
        Arr.join("\n")(
          Arr.map(entries, (e) => `${e.name}\t${e.format}${e.description === undefined ? "" : `\t${e.description}`}`)
        )
      )
    }
  })).pipe(Command.withDescription("List registered templates"))

const templateInspectCommand = Command.make("inspect", {
  name: Argument.String("name").pipe(Argument.withDescription("Registered template name")),
  dir: templateDirFlag,
  json: Flag.Boolean("json").pipe(Flag.withDefault(false), Flag.withDescription("Emit JSON output"))
}, ({ dir, json, name }) =>
  Effect.gen(function*() {
    const regDir = yield* resolveRegistryDir(dir)
    const { bytes, entry } = yield* resolveTemplate(regDir, name)
    const summary = yield* inspectBytes(bytes, { filename: entry.file })
    yield* Console.log(
      json ? Str.trimEnd(formatJson({ template: entry, inspection: summary })) : formatInspection(summary)
    )
  })).pipe(Command.withDescription("Inspect placeholders, layouts, or sheets of a registered template"))

const templateRemoveCommand = Command.make("remove", {
  name: Argument.String("name").pipe(Argument.withDescription("Registered template name")),
  dir: templateDirFlag
}, ({ dir, name }) =>
  Effect.gen(function*() {
    const regDir = yield* resolveRegistryDir(dir)
    yield* removeTemplate(regDir, name)
    yield* Console.log(`Removed template "${name}"`)
  })).pipe(Command.withDescription("Remove a template from the registry"))

const templateNewCommand = Command.make("new", {
  name: Argument.String("name").pipe(Argument.withDescription("Registered template name")),
  output: Argument.String("output").pipe(Argument.withDescription("Output document path (.pptx, .docx, .xlsx)")),
  patch: Flag.String("patch").pipe(
    Flag.optional,
    Flag.withDescription("Optional JSON patch file (or '-') to apply immediately")
  ),
  dir: templateDirFlag
}, ({ dir, name, output, patch }) =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const regDir = yield* resolveRegistryDir(dir)
    let parsedPatch: ReturnType<typeof decodePatchJson> extends Effect.Effect<infer A, any, any> ? A | undefined
      : never
    let baseDir = process.cwd()
    if (Option.isSome(patch)) {
      const specPath = patch.value
      const rawJson = specPath === "-"
        ? yield* readStdinText()
        : yield* fs.readFileString(specPath).pipe(
          Effect.mapError((err) => failOp(`Could not read patch file "${specPath}": ${String(err)}`))
        )
      baseDir = specPath === "-" ? process.cwd() : pathApi.dirname(pathApi.resolve(specPath))
      parsedPatch = yield* decodePatchJson(rawJson)
    }
    const result = yield* instantiateTemplate(regDir, name, output, {
      patch: parsedPatch,
      baseDir
    })
    yield* Console.log(`Created ${result.outPath} from template "${result.entry.name}" (${result.bytes} bytes)`)
  })).pipe(Command.withDescription("Create a new document from a registered template (converting .potx/.dotx/.xltx)"))

const templateCommand = Command.make("template").pipe(
  Command.withDescription("Manage named .potx, .dotx, and .xltx templates"),
  Command.withSubcommands([
    templateAddCommand,
    templateListCommand,
    templateInspectCommand,
    templateRemoveCommand,
    templateNewCommand
  ])
)

// -- run --------------------------------------------------------------------

const signalCodeFromError = (err: unknown): Option.Option<number> => {
  const cause = typeof err === "object" && err !== null && "cause" in err
    ? (err as { readonly cause?: unknown }).cause
    : undefined
  const reasonCause = typeof err === "object" && err !== null && "reason" in err &&
      typeof (err as { readonly reason?: unknown }).reason === "object" &&
      (err as { readonly reason?: unknown }).reason !== null &&
      "cause" in ((err as { readonly reason: { readonly cause?: unknown } }).reason)
    ? (err as { readonly reason: { readonly cause?: unknown } }).reason.cause
    : undefined
  const candidates = [cause, reasonCause, err]
  for (const item of candidates) {
    const msg = item instanceof Error ? item.message : String(item)
    const match = /receipt of signal:\s*'([A-Z0-9]+)'/.exec(msg)
    if (match !== null) {
      const sigName = match[1]! as NodeJS.Signals
      const sigNum = Os.constants.signals[sigName]
      return Option.some(sigNum === undefined ? 1 : 128 + sigNum)
    }
  }
  return Option.none()
}

/**
 * Executes a standalone `.ts`/`.js` script with `@jpowersdev/effect-office`,
 * `effect`, and `@effect/platform-node` pre-resolved via `runHook`.
 */
export const executeRunScript = (script: string, args: ReadonlyArray<string>) =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const spawner = yield* ChildProcessSpawner.ChildProcessSpawner
    const resolvedScript = pathApi.resolve(script)
    const exists = yield* fs.exists(resolvedScript).pipe(Effect.orElseSucceed(() => false))
    if (!exists) {
      return yield* failOp(`Script not found: ${script}`)
    }
    const hookExt = Str.endsWith(".ts")(import.meta.filename) ? "ts" : "js"
    const hookUrl = pathToFileURL(pathApi.resolve(import.meta.dirname, `runHook.${hookExt}`)).href
    const proc = ChildProcess.make(
      process.execPath,
      ["--import", hookUrl, resolvedScript, ...args],
      { stdout: "inherit", stderr: "inherit", stdin: "inherit" }
    )
    const exitCode = yield* spawner.exitCode(proc).pipe(
      Effect.catch((err) => {
        const sigCode = signalCodeFromError(err)
        const failure: CliOpError | CliSilentFailure = Option.isSome(sigCode)
          ? CliSilentFailure.make({ code: sigCode.value })
          : failOp(`Failed to execute script "${script}": ${String(err)}`)
        return Effect.fail(failure)
      })
    )
    if (exitCode !== 0) {
      return yield* CliSilentFailure.make({ code: exitCode })
    }
  })

const runCommand = Command.make("run", {
  script: Argument.String("script").pipe(Argument.withDescription("Path to a .ts or .js script to execute")),
  args: Argument.String("args").pipe(
    Argument.variadic(),
    Argument.withDescription("Arguments and flags forwarded to the script")
  )
}, ({ args, script }) => executeRunScript(script, args)).pipe(
  Command.withDescription("Run a standalone TypeScript/JavaScript script with @jpowersdev/effect-office pre-wired")
)

// -- skill ------------------------------------------------------------------

const skillCommand = Command.make("skill", {}, () =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const skillPath = pathApi.resolve(import.meta.dirname, "..", "SKILL.md")
    const content = yield* fs.readFileString(skillPath).pipe(
      Effect.mapError((err) => failOp(`Could not read bundled SKILL.md: ${String(err)}`))
    )
    yield* Console.log(Str.trimEnd(content))
  })).pipe(Command.withDescription("Print the bundled SKILL.md guide for coding agents"))

// -- root command -----------------------------------------------------------

export const officeCommand = Command.make("office").pipe(
  Command.withDescription(
    "Inspect, read, convert, render, diff, check, replace, patch, and script Office, PDF, Markdown, EPUB, OpenDocument, calendar, contact, and email files"
  ),
  Command.withSubcommands([
    detectCommand,
    inspectCommand,
    readCommand,
    convertCommand,
    renderCommand,
    replaceCommand,
    patchCommand,
    diffCommand,
    checkCommand,
    templateCommand,
    runCommand,
    skillCommand
  ])
)
