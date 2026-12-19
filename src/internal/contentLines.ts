import * as Arr from "effect/Array"
import { pipe } from "effect/Function"
import * as Option from "effect/Option"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { utf8Encode } from "./text.ts"

export interface ContentLine {
  readonly group?: string | undefined
  readonly name: string
  readonly params: ReadonlyArray<readonly [string, ReadonlyArray<string>]>
  readonly value: string
}

export interface Component {
  readonly name: string
  readonly lines: ReadonlyArray<ContentLine>
  readonly children: ReadonlyArray<Component>
}

const syntaxError = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

const isQuotedPrintableLine = (line: string): boolean => {
  const colon = Option.getOrElse(Str.indexOf(":")(line), () => -1)
  if (colon <= 0) return false
  return Str.includes("QUOTED-PRINTABLE")(Str.toUpperCase(Str.slice(0, colon)(line)))
}

/** Strips a leading BOM, normalizes line endings, and unfolds continuation lines (RFC 5545 §3.1 and vCard 2.1 QP). */
export const unfold = (text: string): ReadonlyArray<string> => {
  const clean = Str.startsWith("\uFEFF")(text) ? Str.slice(1)(text) : text
  const raw = Str.split(/\r\n|\n|\r/)(clean)
  const out: Array<string> = []
  let qpContinuation = false
  for (const line of raw) {
    if (qpContinuation && out.length > 0) {
      const prev = out[out.length - 1]!
      out[out.length - 1] = `${Str.slice(0, -1)(prev)}${line}`
      qpContinuation = Str.endsWith("=")(line)
    } else if ((Str.startsWith(" ")(line) || Str.startsWith("\t")(line)) && out.length > 0) {
      out[out.length - 1] = `${out[out.length - 1]!}${Str.slice(1)(line)}`
    } else if (line.length > 0) {
      out.push(line)
      qpContinuation = isQuotedPrintableLine(line) && Str.endsWith("=")(line)
    }
  }
  return out
}

/** Folds a content line at 75 UTF-8 octets using CRLF + single space without splitting characters or QP escapes. */
export const fold = (line: string): string => {
  if (utf8Encode(line).length <= 75) return line
  const qp = isQuotedPrintableLine(line)
  const colonIdx = qp ? Option.getOrElse(Str.indexOf(":")(line), () => -1) : -1
  const tokens: Array<string> = []
  if (!qp || colonIdx < 0) {
    for (const char of line) tokens.push(char)
  } else {
    for (const char of Str.slice(0, colonIdx + 1)(line)) tokens.push(char)
    const rest = Str.slice(colonIdx + 1)(line)
    let i = 0
    while (i < rest.length) {
      if (rest[i] === "=" && i + 2 < rest.length && /^[0-9A-Fa-f]{2}$/.test(Str.slice(i + 1, i + 3)(rest))) {
        tokens.push(Str.slice(i, i + 3)(rest))
        i += 3
      } else {
        const cp = Option.getOrElse(Str.codePointAt(i)(rest), () => 0)
        const ch = String.fromCodePoint(cp)
        tokens.push(ch)
        i += ch.length
      }
    }
  }
  const parts: Array<string> = []
  let current = ""
  let bytes = 0
  let limit = 75
  for (let idx = 0; idx < tokens.length; idx++) {
    const token = tokens[idx]!
    const size = utf8Encode(token).length
    // Never end a folded QP line on a literal '=' (unfold would treat it as a soft line break)
    const wouldEndOnEq = qp && token === "=" && idx + 1 < tokens.length && bytes + size === limit
    if ((bytes + size > limit || wouldEndOnEq) && current.length > 0) {
      let carried = ""
      if (qp) {
        while (Str.endsWith("=")(current) && current.length > 1) {
          carried = `=${carried}`
          current = Str.slice(0, -1)(current)
        }
      }
      parts.push(current)
      current = `${carried}${token}`
      bytes = utf8Encode(current).length
      // Continuation lines start with a single leading space (1 octet)
      limit = 74
    } else {
      current += token
      bytes += size
    }
  }
  if (current.length > 0) parts.push(current)
  return Arr.join(parts, "\r\n ")
}

const splitUnquoted = (input: string, separator: string): ReadonlyArray<string> => {
  const parts: Array<string> = []
  let start = 0
  let quoted = false
  for (let i = 0; i < input.length; i++) {
    const ch = input[i]
    if (ch === "\"") quoted = !quoted
    else if (ch === separator && !quoted) {
      parts.push(Str.slice(start, i)(input))
      start = i + 1
    }
  }
  parts.push(Str.slice(start)(input))
  return parts
}

const decodeRfc6868 = (value: string): string => {
  if (!Str.includes("^")(value)) return value
  let out = ""
  for (let i = 0; i < value.length; i++) {
    if (value[i] === "^" && i + 1 < value.length) {
      const next = value[i + 1]!
      if (next === "^") {
        out += "^"
        i++
        continue
      }
      if (next === "'") {
        out += "\""
        i++
        continue
      }
      if (next === "n") {
        out += "\n"
        i++
        continue
      }
    }
    out += value[i]!
  }
  return out
}

const unquote = (value: string): string => {
  const stripped = value.length >= 2 && Str.startsWith("\"")(value) && Str.endsWith("\"")(value)
    ? Str.slice(1, -1)(value)
    : value
  return decodeRfc6868(stripped)
}

/** Parses a single unfolded RFC 5545 / RFC 6350 content line. */
const parseLine = (raw: string, lineNumber: number): Result.Result<ContentLine, OfficeError> => {
  let colon = -1
  let quoted = false
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i]
    if (ch === "\"") quoted = !quoted
    else if (ch === ":" && !quoted) {
      colon = i
      break
    }
  }
  if (colon <= 0) {
    return Result.fail(syntaxError(`Line ${lineNumber}: missing ":" separator`))
  }
  const head = Str.slice(0, colon)(raw)
  const value = Str.slice(colon + 1)(raw)
  const segments = splitUnquoted(head, ";")
  const namePart = segments[0]!
  const dot = Option.getOrElse(Str.indexOf(".")(namePart), () => -1)
  const group = dot > 0 ? Str.slice(0, dot)(namePart) : undefined
  const name = Str.toUpperCase(dot > 0 ? Str.slice(dot + 1)(namePart) : namePart)
  if (name.length === 0) {
    return Result.fail(syntaxError(`Line ${lineNumber}: empty property name`))
  }
  const params: Array<readonly [string, ReadonlyArray<string>]> = []
  for (const segment of Arr.drop(segments, 1)) {
    const eq = Option.getOrElse(Str.indexOf("=")(segment), () => -1)
    if (eq === 0) return Result.fail(syntaxError(`Line ${lineNumber}: invalid parameter "${segment}"`))
    if (eq < 0) {
      const bare = Str.trim(segment)
      if (bare.length > 0) params.push([Str.toUpperCase(bare), []])
      continue
    }
    const key = Str.toUpperCase(Str.slice(0, eq)(segment))
    const values = Arr.map(splitUnquoted(Str.slice(eq + 1)(segment), ","), unquote)
    params.push([key, values])
  }
  return Result.succeed({ ...(group === undefined ? {} : { group }), name, params, value })
}

const stripLineBreaks = (value: string): string => Str.replace(/\r\n|\r|\n/g, "\\n")(value)

const formatParamValue = (value: string): string => {
  const escaped = pipe(
    value,
    Str.replaceAll("^", "^^"),
    Str.replace(/\r\n|\r|\n/g, "^n"),
    Str.replaceAll("\"", "^'")
  )
  return /[:;,]/.test(escaped) ? `"${escaped}"` : escaped
}

const formatLine = (line: ContentLine): string => {
  const head = line.group === undefined ? line.name : `${line.group}.${line.name}`
  const params = Arr.map(
    line.params,
    ([key, values]) => values.length === 0 ? `;${key}` : `;${key}=${Arr.join(Arr.map(values, formatParamValue), ",")}`
  )
  return fold(`${head}${Arr.join(params, "")}:${stripLineBreaks(line.value)}`)
}

export const escapeText = (text: string): string =>
  pipe(
    text,
    Str.replaceAll("\\", "\\\\"),
    Str.replaceAll("\r\n", "\\n"),
    Str.replaceAll("\r", "\\n"),
    Str.replaceAll("\n", "\\n"),
    Str.replaceAll(";", "\\;"),
    Str.replaceAll(",", "\\,")
  )

export const unescapeText = (text: string): string => {
  let out = ""
  for (let i = 0; i < text.length; i++) {
    if (text[i] === "\\" && i + 1 < text.length) {
      const next = text[++i]!
      out += next === "n" || next === "N" ? "\n" : next
    } else {
      out += text[i]!
    }
  }
  return out
}

interface MutableComponent {
  readonly name: string
  readonly lines: Array<ContentLine>
  readonly children: Array<Component>
}

/** Parses `BEGIN:X` ... `END:X` component trees from RFC 5545 / RFC 6350 text. */
export const parseComponents = (text: string): Result.Result<ReadonlyArray<Component>, OfficeError> => {
  const roots: Array<Component> = []
  const stack: Array<MutableComponent> = []
  const rawLines = unfold(text)
  for (const [index, raw] of rawLines.entries()) {
    const parsed = parseLine(raw, index + 1)
    if (Result.isFailure(parsed)) return Result.fail(parsed.failure)
    const line = parsed.success
    if (line.name === "BEGIN") {
      stack.push({ name: Str.toUpperCase(Str.trim(line.value)), lines: [], children: [] })
    } else if (line.name === "END") {
      const target = Str.toUpperCase(Str.trim(line.value))
      const top = stack.pop()
      if (top === undefined || top.name !== target) {
        return Result.fail(
          syntaxError(
            `Line ${index + 1}: unexpected END:${target}${top === undefined ? "" : ` (expected END:${top.name})`}`
          )
        )
      }
      const parent = stack[stack.length - 1]
      if (parent === undefined) roots.push(top)
      else parent.children.push(top)
    } else {
      const current = stack[stack.length - 1]
      if (current === undefined) {
        return Result.fail(syntaxError(`Line ${index + 1}: property ${line.name} outside BEGIN/END`))
      }
      current.lines.push(line)
    }
  }
  if (stack.length > 0) {
    return Result.fail(syntaxError(`Unclosed component BEGIN:${stack[stack.length - 1]!.name}`))
  }
  return Result.succeed(roots)
}

const formatComponent = (component: Component): ReadonlyArray<string> => [
  `BEGIN:${component.name}`,
  ...Arr.map(component.lines, formatLine),
  ...Arr.flatMap(component.children, formatComponent),
  `END:${component.name}`
]

export const formatComponents = (components: ReadonlyArray<Component>): string =>
  `${Arr.join(Arr.flatMap(components, formatComponent), "\r\n")}\r\n`

export const getLine = (component: Component, name: string): ContentLine | undefined =>
  Arr.filter(component.lines, (line) => line.name === name)[0]

export const getLines = (component: Component, name: string): ReadonlyArray<ContentLine> =>
  Arr.filter(component.lines, (line) => line.name === name)

export const getParam = (line: ContentLine, name: string): ReadonlyArray<string> =>
  Arr.filter(line.params, ([key]) => key === name)[0]?.[1] ?? []

export const line = (
  name: string,
  value: string,
  params: ReadonlyArray<readonly [string, ReadonlyArray<string>]> = []
): ContentLine => ({ name, params, value })
