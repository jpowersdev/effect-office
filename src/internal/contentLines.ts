import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { pipe } from "effect/Function"
import * as Option from "effect/Option"
import * as Result from "effect/Result"
import * as Stream from "effect/Stream"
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

/** Parses `BEGIN:X` ... `END:X` component trees from already-unfolded logical lines. */
export const parseUnfoldedComponents = (
  rawLines: ReadonlyArray<string>
): Result.Result<ReadonlyArray<Component>, OfficeError> => {
  const roots: Array<Component> = []
  const stack: Array<MutableComponent> = []
  for (const [index, raw] of rawLines.entries()) {
    const parsed = parseLine(raw, index + 1)
    if (Result.isFailure(parsed)) return Result.fail(parsed.failure)
    const line = parsed.success
    if (line.name === "BEGIN") {
      if (stack.length >= maxStreamNestingDepth) {
        return Result.fail(
          syntaxError(`Component exceeds maximum nesting depth (${maxStreamNestingDepth})`)
        )
      }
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

/** Parses `BEGIN:X` ... `END:X` component trees from RFC 5545 / RFC 6350 text. */
export const parseComponents = (text: string): Result.Result<ReadonlyArray<Component>, OfficeError> =>
  parseUnfoldedComponents(unfold(text))

export const maxStreamLineLength = 16 * 1024 * 1024
export const maxStreamComponentChars = 32 * 1024 * 1024
export const maxStreamNestingDepth = 64

/**
 * Streams unfolded logical content lines in O(n) time from arbitrary UTF-8 byte
 * chunks, handling CRLF/CR/LF boundaries, empty chunks, BOM, RFC 5545/6350
 * folding, and vCard 2.1 quoted-printable soft breaks without rescanning
 * accumulated fragments. Emits every completed logical line before surfacing
 * any subsequent line-length error.
 */
export const streamLogicalLines = <E = never, R = never>(
  bytes: Stream.Stream<Uint8Array, E, R>,
  shouldFlushImmediately?: (line: string) => boolean
): Stream.Stream<string, OfficeError | E, R> =>
  Stream.suspend(() => {
    let atStart = true
    let trailingCr = false
    let pendingParts: Array<string> = []
    let pendingLen = 0

    let hasCurrent = false
    let currentParts: Array<string> = []
    let currentLen = 0
    let qpContinuation = false
    let failed = false

    const maxFlushCandidateLen = 32
    let candidate = ""
    let candidateTrailingWs = false
    let candidateFailed = false
    let candidateChanged = false

    const resetCandidate = (frag: string): void => {
      candidate = ""
      candidateTrailingWs = false
      candidateFailed = shouldFlushImmediately === undefined
      candidateChanged = false
      feedCandidate(frag)
    }

    const feedCandidate = (frag: string): void => {
      if (candidateFailed || frag.length === 0) return
      const t = Str.trim(frag)
      if (t.length === 0) {
        if (candidate.length > 0) candidateTrailingWs = true
        return
      }
      const startsWs = frag[0] !== t[0]
      const endsWs = frag[frag.length - 1] !== t[t.length - 1]
      if (candidate.length > 0 && (candidateTrailingWs || startsWs)) {
        candidateFailed = true
        return
      }
      if (candidate.length + t.length > maxFlushCandidateLen) {
        candidateFailed = true
        return
      }
      candidate += t
      candidateTrailingWs = endsWs
      candidateChanged = true
    }

    const stripTrailingEqFromCurrent = (): void => {
      for (let i = currentParts.length - 1; i >= 0; i--) {
        const p = currentParts[i]!
        if (p.length > 0) {
          currentParts[i] = Str.slice(0, -1)(p)
          currentLen -= 1
          return
        }
      }
    }

    const flushCurrentLine = (cur: Array<Result.Result<string, OfficeError>>): void => {
      if (!hasCurrent) return
      cur.push(Result.succeed(currentParts.length === 1 ? currentParts[0]! : Arr.join(currentParts, "")))
      currentParts = []
      currentLen = 0
      hasCurrent = false
      qpContinuation = false
      candidate = ""
      candidateTrailingWs = false
      candidateFailed = true
      candidateChanged = false
    }

    const maybeFlushImmediate = (
      chunks: Array<Array<Result.Result<string, OfficeError>>>,
      cur: Array<Result.Result<string, OfficeError>>
    ): Array<Result.Result<string, OfficeError>> => {
      if (
        hasCurrent &&
        !qpContinuation &&
        shouldFlushImmediately !== undefined &&
        !candidateFailed &&
        candidateChanged &&
        candidate.length > 0
      ) {
        candidateChanged = false
        if (shouldFlushImmediately(candidate)) {
          cur.push(Result.succeed(currentParts.length === 1 ? currentParts[0]! : Arr.join(currentParts, "")))
          chunks.push(cur)
          currentParts = []
          currentLen = 0
          hasCurrent = false
          candidate = ""
          candidateTrailingWs = false
          candidateFailed = true
          return []
        }
      }
      return cur
    }

    const emitOverflow = (
      chunks: Array<Array<Result.Result<string, OfficeError>>>,
      cur: Array<Result.Result<string, OfficeError>>,
      firstChar?: string
    ): void => {
      if (firstChar !== undefined && hasCurrent && !qpContinuation && firstChar !== " " && firstChar !== "\t") {
        flushCurrentLine(cur)
      }
      if (cur.length > 0) chunks.push(cur)
      chunks.push([
        Result.fail(syntaxError(`Streamed content line exceeds maximum length (${maxStreamLineLength} chars)`))
      ])
      failed = true
    }

    const pushPhysicalLine = (
      phys: string,
      chunks: Array<Array<Result.Result<string, OfficeError>>>,
      cur: Array<Result.Result<string, OfficeError>>
    ): Array<Result.Result<string, OfficeError>> | undefined => {
      if (qpContinuation && hasCurrent) {
        stripTrailingEqFromCurrent()
        if (currentLen + phys.length > maxStreamLineLength) {
          emitOverflow(chunks, cur)
          return undefined
        }
        if (phys.length > 0) {
          currentParts.push(phys)
          currentLen += phys.length
        }
        candidateFailed = true
        qpContinuation = Str.endsWith("=")(phys)
        return cur
      }
      if ((Str.startsWith(" ")(phys) || Str.startsWith("\t")(phys)) && hasCurrent) {
        const cont = Str.slice(1)(phys)
        if (currentLen + cont.length > maxStreamLineLength) {
          emitOverflow(chunks, cur)
          return undefined
        }
        if (cont.length > 0) {
          currentParts.push(cont)
          currentLen += cont.length
          feedCandidate(cont)
        }
        return maybeFlushImmediate(chunks, cur)
      }
      if (phys.length > 0) {
        if (hasCurrent) {
          cur.push(Result.succeed(currentParts.length === 1 ? currentParts[0]! : Arr.join(currentParts, "")))
        }
        currentParts = [phys]
        currentLen = phys.length
        hasCurrent = true
        qpContinuation = isQuotedPrintableLine(phys) && Str.endsWith("=")(phys)
        if (qpContinuation) {
          candidateFailed = true
          return cur
        }
        resetCandidate(phys)
        return maybeFlushImmediate(chunks, cur)
      }
      return cur
    }

    const emitChunks = (
      chunks: ReadonlyArray<ReadonlyArray<Result.Result<string, OfficeError>>>
    ): Stream.Stream<Result.Result<string, OfficeError>> =>
      chunks.length === 0
        ? Stream.empty
        : chunks.length === 1
        ? Stream.fromArray(chunks[0]!)
        : Stream.fromIterable(chunks).pipe(Stream.flatMap((c) => Stream.fromArray(c)))

    const body = bytes.pipe(
      Stream.decodeText(),
      Stream.map((chunk): ReadonlyArray<ReadonlyArray<Result.Result<string, OfficeError>>> => {
        if (failed || chunk.length === 0) return []
        let text = chunk
        if (atStart) {
          atStart = false
          if (Str.startsWith("\uFEFF")(text)) text = Str.slice(1)(text)
          if (text.length === 0) return []
        }
        let start = 0
        if (trailingCr) {
          trailingCr = false
          if (text[0] === "\n") start = 1
        }
        const chunks: Array<Array<Result.Result<string, OfficeError>>> = []
        let cur: Array<Result.Result<string, OfficeError>> = []
        let segStart = start
        for (let i = start; i < text.length; i++) {
          const ch = text[i]
          if (ch === "\r" || ch === "\n") {
            const slice = Str.slice(segStart, i)(text)
            if (pendingLen + slice.length > maxStreamLineLength) {
              const firstChar = pendingParts.length > 0 ? pendingParts[0]![0] : text[segStart]
              emitOverflow(chunks, cur, firstChar)
              return chunks
            }
            const phys = pendingParts.length === 0
              ? slice
              : (pendingParts.push(slice), Arr.join(pendingParts, ""))
            pendingParts = []
            pendingLen = 0
            const nextCur = pushPhysicalLine(phys, chunks, cur)
            if (nextCur === undefined) return chunks
            cur = nextCur
            if (ch === "\r") {
              if (i + 1 < text.length && text[i + 1] === "\n") {
                i++
              } else if (i + 1 === text.length) {
                trailingCr = true
              }
            }
            segStart = i + 1
          }
        }
        if (segStart < text.length) {
          const rem = Str.slice(segStart)(text)
          if (pendingLen + rem.length > maxStreamLineLength) {
            const firstChar = pendingParts.length > 0 ? pendingParts[0]![0] : text[segStart]
            emitOverflow(chunks, cur, firstChar)
            return chunks
          }
          pendingParts.push(rem)
          pendingLen += rem.length
        }
        if (cur.length > 0) chunks.push(cur)
        return chunks
      }),
      Stream.flatMap(emitChunks),
      Stream.mapEffect(Effect.fromResult)
    )

    const tail = Stream.fromEffect(
      Effect.sync((): ReadonlyArray<ReadonlyArray<Result.Result<string, OfficeError>>> => {
        if (failed) return []
        const chunks: Array<Array<Result.Result<string, OfficeError>>> = []
        let cur: Array<Result.Result<string, OfficeError>> = []
        if (pendingParts.length > 0) {
          const phys = pendingParts.length === 1 ? pendingParts[0]! : Arr.join(pendingParts, "")
          pendingParts = []
          pendingLen = 0
          const nextCur = pushPhysicalLine(phys, chunks, cur)
          if (nextCur === undefined) return chunks
          cur = nextCur
        }
        if (hasCurrent) {
          flushCurrentLine(cur)
        }
        if (cur.length > 0) chunks.push(cur)
        return chunks
      })
    ).pipe(
      Stream.flatMap(emitChunks),
      Stream.mapEffect(Effect.fromResult)
    )

    return Stream.concat(body, tail)
  })
