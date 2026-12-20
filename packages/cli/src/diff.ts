import {
  Convert,
  Detect,
  Eml,
  Ical,
  Markdown,
  Mbox,
  Ods,
  type OfficeError,
  Vcard,
  Xlsx
} from "@jpowersdev/effect-office"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import { type CliOpError, failOp } from "./errors.ts"

export interface DiffOptions {
  readonly leftName: string
  readonly rightName: string
  readonly sheet?: string | undefined
  readonly password?: string | undefined
}

export interface DiffResult {
  readonly equal: boolean
  readonly leftFormat: Detect.FormatId
  readonly rightFormat: Detect.FormatId
  readonly added: number
  readonly removed: number
  readonly unified: string
}

const extractComparableText = (
  bytes: Uint8Array,
  filename: string,
  options: { readonly sheet?: string | undefined; readonly password?: string | undefined }
): Effect.Effect<{ readonly format: Detect.FormatId; readonly text: string }, CliOpError | OfficeError.OfficeError> =>
  Effect.gen(function*() {
    const detectedOpt = yield* Detect.detect(bytes, { filename })
    if (Option.isNone(detectedOpt)) {
      return yield* failOp(`Could not detect format for "${filename}"`)
    }
    const format = detectedOpt.value.format

    switch (format) {
      case "xlsx":
      case "xltx":
      case "xlsm": {
        const wb = yield* Xlsx.decode(bytes)
        const names = options.sheet !== undefined ? [options.sheet] : Xlsx.sheetNames(wb)
        const parts: Array<string> = []
        for (const name of names) {
          const csv = yield* Xlsx.toCsv(wb, name)
          parts.push(`## Sheet: ${name}\n${csv}`)
        }
        return { format, text: Arr.join("\n")(parts) }
      }
      case "ods": {
        const wb = yield* Ods.decode(bytes)
        const names = options.sheet !== undefined ? [options.sheet] : Ods.sheetNames(wb)
        const parts: Array<string> = []
        for (const name of names) {
          const csv = yield* Ods.toCsv(wb, name)
          parts.push(`## Sheet: ${name}\n${csv}`)
        }
        return { format, text: Arr.join("\n")(parts) }
      }
      case "ics": {
        const cal = yield* Ical.decode(bytes)
        const lines = cal.pipe(
          Ical.events,
          Arr.map((e) => `${e.uid}\t${e.summary}\t${e.start?.toString() ?? ""}\t${e.end?.toString() ?? ""}`)
        )
        return { format, text: Arr.join("\n")(lines) }
      }
      case "vcf": {
        const book = yield* Vcard.decode(bytes)
        const lines = book.pipe(
          Vcard.contacts,
          Arr.map((c) =>
            `${c.fullName}\t${c.organization ?? ""}\t${Arr.join(",")(Arr.map(c.emails ?? [], (e) => e.value))}`
          )
        )
        return { format, text: Arr.join("\n")(lines) }
      }
      case "mbox": {
        const entries = yield* Mbox.decode(bytes).pipe(Stream.runCollect)
        const lines = Arr.map(
          entries,
          (e) => `${Eml.from(e.email) ?? ""}\t${Eml.subject(e.email) ?? ""}\t${Str.trim(Eml.text(e.email) ?? "")}`
        )
        return { format, text: Arr.join("\n")(lines) }
      }
      default: {
        const doc = yield* Convert.decodeDocument(bytes, {
          filename,
          sheet: options.sheet,
          password: options.password
        })
        const md = doc.pipe(Convert.documentToMarkdown, Markdown.encodeString)
        return { format, text: md }
      }
    }
  })

type EditOp =
  | { readonly kind: "equal"; readonly line: string }
  | { readonly kind: "remove"; readonly line: string }
  | { readonly kind: "add"; readonly line: string }

/** LCS line diff with linear fallback for very large inputs. */
const diffLines = (left: ReadonlyArray<string>, right: ReadonlyArray<string>): ReadonlyArray<EditOp> => {
  const m = left.length
  const n = right.length
  // Trim common prefix and suffix to keep DP matrix small
  let start = 0
  while (start < m && start < n && left[start] === right[start]) start++
  let endL = m
  let endR = n
  while (endL > start && endR > start && left[endL - 1] === right[endR - 1]) {
    endL--
    endR--
  }

  const out: Array<EditOp> = []
  for (let i = 0; i < start; i++) out.push({ kind: "equal", line: left[i]! })

  const midL = endL - start
  const midR = endR - start
  if (midL === 0) {
    for (let j = start; j < endR; j++) out.push({ kind: "add", line: right[j]! })
  } else if (midR === 0) {
    for (let i = start; i < endL; i++) out.push({ kind: "remove", line: left[i]! })
  } else if (midL * midR > 4_000_000) {
    // Bounded memory fallback for huge files
    for (let i = start; i < endL; i++) out.push({ kind: "remove", line: left[i]! })
    for (let j = start; j < endR; j++) out.push({ kind: "add", line: right[j]! })
  } else {
    const stride = midR + 1
    const dp = new Int32Array((midL + 1) * stride)
    for (let i = midL - 1; i >= 0; i--) {
      for (let j = midR - 1; j >= 0; j--) {
        dp[i * stride + j] = left[start + i] === right[start + j]
          ? dp[(i + 1) * stride + (j + 1)]! + 1
          : Math.max(dp[(i + 1) * stride + j]!, dp[i * stride + (j + 1)]!)
      }
    }
    let i = 0
    let j = 0
    while (i < midL && j < midR) {
      if (left[start + i] === right[start + j]) {
        out.push({ kind: "equal", line: left[start + i]! })
        i++
        j++
      } else if (dp[(i + 1) * stride + j]! >= dp[i * stride + (j + 1)]!) {
        out.push({ kind: "remove", line: left[start + i]! })
        i++
      } else {
        out.push({ kind: "add", line: right[start + j]! })
        j++
      }
    }
    while (i < midL) {
      out.push({ kind: "remove", line: left[start + i]! })
      i++
    }
    while (j < midR) {
      out.push({ kind: "add", line: right[start + j]! })
      j++
    }
  }

  for (let i = endL; i < m; i++) out.push({ kind: "equal", line: left[i]! })
  return out
}

const formatUnified = (leftName: string, rightName: string, ops: ReadonlyArray<EditOp>): string => {
  const context = 3
  const changedIndices: Array<number> = []
  for (let i = 0; i < ops.length; i++) {
    if (ops[i]!.kind !== "equal") changedIndices.push(i)
  }
  if (changedIndices.length === 0) return ""

  const lines: Array<string> = [`--- ${leftName}`, `+++ ${rightName}`]
  let idx = 0
  while (idx < changedIndices.length) {
    const hunkStart = Math.max(0, changedIndices[idx]! - context)
    let hunkEnd = Math.min(ops.length - 1, changedIndices[idx]! + context)
    while (idx + 1 < changedIndices.length && changedIndices[idx + 1]! - context <= hunkEnd + 1) {
      idx++
      hunkEnd = Math.min(ops.length - 1, changedIndices[idx]! + context)
    }
    let leftStart = 1
    let rightStart = 1
    for (let k = 0; k < hunkStart; k++) {
      if (ops[k]!.kind !== "add") leftStart++
      if (ops[k]!.kind !== "remove") rightStart++
    }
    let leftCount = 0
    let rightCount = 0
    const hunkLines: Array<string> = []
    for (let k = hunkStart; k <= hunkEnd; k++) {
      const op = ops[k]!
      if (op.kind === "equal") {
        leftCount++
        rightCount++
        hunkLines.push(` ${op.line}`)
      } else if (op.kind === "remove") {
        leftCount++
        hunkLines.push(`-${op.line}`)
      } else {
        rightCount++
        hunkLines.push(`+${op.line}`)
      }
    }
    lines.push(`@@ -${leftStart},${leftCount} +${rightStart},${rightCount} @@`)
    for (const hl of hunkLines) lines.push(hl)
    idx++
  }
  return `${Arr.join("\n")(lines)}\n`
}

export const diffBytes = (
  leftBytes: Uint8Array,
  rightBytes: Uint8Array,
  options: DiffOptions
): Effect.Effect<DiffResult, CliOpError | OfficeError.OfficeError> =>
  Effect.gen(function*() {
    const left = yield* extractComparableText(leftBytes, options.leftName, options)
    const right = yield* extractComparableText(rightBytes, options.rightName, options)
    const leftLines = left.text.length === 0 ? [] : Str.split("\n")(Str.replace(/\r\n/g, "\n")(left.text))
    const rightLines = right.text.length === 0 ? [] : Str.split("\n")(Str.replace(/\r\n/g, "\n")(right.text))
    const ops = diffLines(leftLines, rightLines)
    let added = 0
    let removed = 0
    for (const op of ops) {
      if (op.kind === "add") added++
      else if (op.kind === "remove") removed++
    }
    return {
      equal: added === 0 && removed === 0,
      leftFormat: left.format,
      rightFormat: right.format,
      added,
      removed,
      unified: formatUnified(options.leftName, options.rightName, ops)
    }
  })
