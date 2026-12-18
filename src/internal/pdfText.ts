import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { OfficeError } from "../OfficeError.ts"
import { inflateZlib, isArray, isDict, isName, isRef, isStream, type PdfStream, type PdfValue } from "./pdfObjects.ts"

// Full Windows-1252 / WinAnsi mapping for 0x80..0x9F
const winAnsiDecode: Readonly<Record<number, string>> = {
  0x80: "\u20AC",
  0x82: "\u201A",
  0x83: "\u0192",
  0x84: "\u201E",
  0x85: "\u2026",
  0x86: "\u2020",
  0x87: "\u2021",
  0x88: "\u02C6",
  0x89: "\u2030",
  0x8A: "\u0160",
  0x8B: "\u2039",
  0x8C: "\u0152",
  0x8E: "\u017D",
  0x91: "\u2018",
  0x92: "\u2019",
  0x93: "\u201C",
  0x94: "\u201D",
  0x95: "\u2022",
  0x96: "\u2013",
  0x97: "\u2014",
  0x98: "\u02DC",
  0x99: "\u2122",
  0x9A: "\u0161",
  0x9B: "\u203A",
  0x9C: "\u0153",
  0x9E: "\u017E",
  0x9F: "\u0178"
}

interface ToUnicodeMap {
  readonly codeBytes: number
  readonly map: ReadonlyMap<number, string>
}

const decodeUtf16Hex = (hex: string): string => {
  const padded = hex.length % 2 === 1 ? `0${hex}` : hex
  if (padded.length <= 2) {
    return String.fromCharCode(Number.parseInt(padded, 16))
  }
  const units: Array<number> = []
  for (let i = 0; i + 4 <= padded.length; i += 4) {
    units.push(Number.parseInt(Str.slice(i, i + 4)(padded), 16))
  }
  return String.fromCharCode(...units)
}

const parseToUnicode = (cmapText: string): ToUnicodeMap => {
  const map = new Map<number, string>()
  let codeBytes = 1

  const bfcharBlocks = Str.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)(cmapText)
  for (const block of bfcharBlocks) {
    const body = block[1] ?? ""
    for (const pair of Str.matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/g)(body)) {
      const srcHex = pair[1]!
      const dstHex = pair[2]!
      if (srcHex.length >= 4) codeBytes = 2
      map.set(Number.parseInt(srcHex, 16), decodeUtf16Hex(dstHex))
    }
  }

  const bfrangeBlocks = Str.matchAll(/beginbfrange([\s\S]*?)endbfrange/g)(cmapText)
  for (const block of bfrangeBlocks) {
    const body = block[1] ?? ""
    // <start> <end> <dstStart>
    for (const entry of Str.matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>/g)(body)) {
      const startHex = entry[1]!
      const endHex = entry[2]!
      const dstHex = entry[3]!
      if (startHex.length >= 4) codeBytes = 2
      const start = Number.parseInt(startHex, 16)
      const end = Number.parseInt(endHex, 16)
      const baseCode = Number.parseInt(dstHex, 16)
      const count = Math.min(end - start + 1, 4096)
      for (let i = 0; i < count; i++) {
        map.set(start + i, String.fromCodePoint(baseCode + i))
      }
    }
    // <start> <end> [<dst1> <dst2> ...]
    for (const entry of Str.matchAll(/<([0-9a-fA-F]+)>\s*<([0-9a-fA-F]+)>\s*\[([^\]]+)\]/g)(body)) {
      const startHex = entry[1]!
      const list = entry[3] ?? ""
      if (startHex.length >= 4) codeBytes = 2
      const start = Number.parseInt(startHex, 16)
      let idx = 0
      for (const hexMatch of Str.matchAll(/<([0-9a-fA-F]+)>/g)(list)) {
        map.set(start + idx, decodeUtf16Hex(hexMatch[1]!))
        idx++
      }
    }
  }

  return { codeBytes, map }
}

const decodeRawStream = (stream: PdfStream): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const filter = stream.dict.entries.get("Filter")
    const filters = isName(filter)
      ? [filter.value]
      : isArray(filter)
      ? Arr.flatMap(filter.items, (v) => isName(v) ? [v.value] : [])
      : []
    let data = stream.data
    for (const name of filters) {
      if (name === "FlateDecode") {
        data = yield* inflateZlib(data)
      }
    }
    return data
  })

const resolve = (objects: ReadonlyMap<number, PdfValue>, value: PdfValue | undefined): PdfValue | undefined =>
  isRef(value) ? objects.get(value.id) : value

const decodeStringBytes = (bytes: Uint8Array, cmap: ToUnicodeMap | undefined): string => {
  if (cmap !== undefined && cmap.map.size > 0) {
    let out = ""
    const step = cmap.codeBytes
    for (let i = 0; i < bytes.length; i += step) {
      const code = step === 2 && i + 1 < bytes.length
        ? (bytes[i]! << 8) | bytes[i + 1]!
        : bytes[i]!
      out += cmap.map.get(code) ??
        (Num.between(code, { minimum: 32, maximum: 126 }) ? String.fromCharCode(code) : "")
    }
    return out
  }
  let out = ""
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i]!
    out += winAnsiDecode[b] ?? String.fromCharCode(b)
  }
  return out
}

type StreamToken =
  | { readonly _tag: "Bytes"; readonly bytes: Uint8Array }
  | { readonly _tag: "Name"; readonly value: string }
  | { readonly _tag: "Number"; readonly value: number }
  | { readonly _tag: "Array"; readonly items: ReadonlyArray<StreamToken> }
  | { readonly _tag: "Op"; readonly name: string }

const isDelim = (b: number): boolean =>
  b === 0x20 || b === 0x09 || b === 0x0a || b === 0x0d || b === 0x0c || b === 0x00 ||
  b === 0x28 || b === 0x29 || b === 0x3c || b === 0x3e || b === 0x5b || b === 0x5d ||
  b === 0x2f || b === 0x25

const tokenizeStream = (data: Uint8Array): ReadonlyArray<StreamToken> => {
  const tokens: Array<StreamToken> = []
  let pos = 0

  const skipSpace = () => {
    while (pos < data.length) {
      const b = data[pos]!
      if (b === 0x20 || b === 0x09 || b === 0x0a || b === 0x0d || b === 0x0c || b === 0x00) {
        pos++
      } else if (b === 0x25) {
        while (pos < data.length && data[pos] !== 0x0a && data[pos] !== 0x0d) pos++
      } else {
        break
      }
    }
  }

  const readLiteral = (): Uint8Array => {
    pos++
    let depth = 1
    const bytes: Array<number> = []
    while (pos < data.length && depth > 0) {
      const b = data[pos++]!
      if (b === 0x5c && pos < data.length) {
        const next = data[pos++]!
        if (next === 0x6e) bytes.push(0x0a)
        else if (next === 0x72) bytes.push(0x0d)
        else if (next === 0x74) bytes.push(0x09)
        else if (next === 0x62) bytes.push(0x08)
        else if (next === 0x66) bytes.push(0x0c)
        else if (Num.between(next, { minimum: 0x30, maximum: 0x37 })) {
          let oct = String.fromCharCode(next)
          for (let k = 0; k < 2 && pos < data.length; k++) {
            const d = data[pos]!
            if (Num.between(d, { minimum: 0x30, maximum: 0x37 })) {
              oct += String.fromCharCode(d)
              pos++
            } else {
              break
            }
          }
          bytes.push(Number.parseInt(oct, 8) & 0xff)
        } else if (next === 0x0d && data[pos] === 0x0a) pos++
        else if (next === 0x0a) {
          // line continuation
        } else bytes.push(next)
      } else if (b === 0x28) {
        depth++
        bytes.push(b)
      } else if (b === 0x29) {
        depth--
        if (depth > 0) bytes.push(b)
      } else {
        bytes.push(b)
      }
    }
    return new Uint8Array(bytes)
  }

  const readHex = (): Uint8Array => {
    pos++
    let hex = ""
    while (pos < data.length && data[pos] !== 0x3e) {
      const b = data[pos++]!
      if (
        Num.between(b, { minimum: 0x30, maximum: 0x39 }) ||
        Num.between(b, { minimum: 0x41, maximum: 0x46 }) ||
        Num.between(b, { minimum: 0x61, maximum: 0x66 })
      ) {
        hex += String.fromCharCode(b)
      }
    }
    if (pos < data.length) pos++
    if (hex.length % 2 === 1) hex += "0"
    const out = new Uint8Array(hex.length / 2)
    for (let i = 0; i < out.length; i++) {
      out[i] = Number.parseInt(Str.slice(i * 2, i * 2 + 2)(hex), 16)
    }
    return out
  }

  const readToken = (): StreamToken | undefined => {
    skipSpace()
    if (pos >= data.length) return undefined
    const b = data[pos]!
    if (b === 0x28) return { _tag: "Bytes", bytes: readLiteral() }
    if (b === 0x3c) {
      if (data[pos + 1] === 0x3c) {
        // Inline dict << ... >>: skip
        pos += 2
        let depth = 1
        while (pos + 1 < data.length && depth > 0) {
          if (data[pos] === 0x3c && data[pos + 1] === 0x3c) {
            depth++
            pos += 2
          } else if (data[pos] === 0x3e && data[pos + 1] === 0x3e) {
            depth--
            pos += 2
          } else {
            pos++
          }
        }
        return readToken()
      }
      return { _tag: "Bytes", bytes: readHex() }
    }
    if (b === 0x5b) {
      pos++
      const items: Array<StreamToken> = []
      while (pos < data.length) {
        skipSpace()
        if (data[pos] === 0x5d) {
          pos++
          break
        }
        const item = readToken()
        if (item === undefined) break
        items.push(item)
      }
      return { _tag: "Array", items }
    }
    if (b === 0x2f) {
      pos++
      let name = ""
      while (pos < data.length && !isDelim(data[pos]!)) name += String.fromCharCode(data[pos++]!)
      return { _tag: "Name", value: name }
    }
    let word = ""
    while (pos < data.length && !isDelim(data[pos]!)) word += String.fromCharCode(data[pos++]!)
    if (word.length === 0) {
      pos++
      return readToken()
    }
    const parsed = Num.parse(word)
    if (Option.isSome(parsed)) return { _tag: "Number", value: parsed.value }
    return { _tag: "Op", name: word }
  }

  while (pos < data.length) {
    const tok = readToken()
    if (tok === undefined) break
    tokens.push(tok)
  }
  return tokens
}

export const extractExistingPageText = (
  objects: ReadonlyMap<number, PdfValue>,
  pageId: number
): Effect.Effect<string, OfficeError> =>
  Effect.gen(function*() {
    const pageDict = objects.get(pageId)
    if (!isDict(pageDict)) return ""

    // Load ToUnicode maps for fonts declared on the page's /Resources
    const cmaps = new Map<string, ToUnicodeMap>()
    const resources = resolve(objects, pageDict.entries.get("Resources"))
    const fonts = isDict(resources) ? resolve(objects, resources.entries.get("Font")) : undefined
    if (isDict(fonts)) {
      for (const [fontName, fontVal] of fonts.entries) {
        const fontDict = resolve(objects, fontVal)
        if (!isDict(fontDict)) continue
        const toUni = resolve(objects, fontDict.entries.get("ToUnicode"))
        if (isStream(toUni)) {
          const decoded = yield* decodeRawStream(toUni)
          cmaps.set(fontName, parseToUnicode(new TextDecoder("latin1").decode(decoded)))
        }
      }
    }

    // Collect and decompress /Contents streams
    const contentsVal = pageDict.entries.get("Contents")
    const streamRefs: ReadonlyArray<PdfValue> = isArray(contentsVal)
      ? contentsVal.items
      : contentsVal === undefined
      ? []
      : [contentsVal]

    const chunks: Array<Uint8Array> = []
    for (const ref of streamRefs) {
      const resolved = resolve(objects, ref)
      if (isStream(resolved)) {
        const decoded = yield* decodeRawStream(resolved)
        chunks.push(decoded)
      }
    }
    if (chunks.length === 0) return ""

    let totalLen = 0
    for (const c of chunks) totalLen += c.length + 1
    const combined = new Uint8Array(totalLen)
    let off = 0
    for (const c of chunks) {
      combined.set(c, off)
      off += c.length
      combined[off++] = 0x0a
    }

    const tokens = tokenizeStream(combined)
    const lines: Array<string> = []
    let currentLine = ""
    let currentFont: string | undefined
    let fontSize = 10
    let lastY: number | undefined
    let operands: Array<StreamToken> = []

    const flushLine = () => {
      const trimmed = Str.trim(currentLine)
      if (trimmed.length > 0) lines.push(trimmed)
      currentLine = ""
    }

    const emitText = (text: string) => {
      if (text.length === 0) return
      if (currentLine.length > 0 && !Str.endsWith(" ")(currentLine) && !Str.startsWith(" ")(text)) {
        currentLine += " "
      }
      currentLine += text
    }

    for (const tok of tokens) {
      if (tok._tag !== "Op") {
        operands.push(tok)
        continue
      }
      const op = tok.name
      if (op === "BT") {
        // Begin text object
      } else if (op === "ET") {
        // End text object
      } else if (op === "Tf") {
        const f = operands[0]
        const s = operands[1]
        if (f?._tag === "Name") currentFont = f.value
        if (s?._tag === "Number") fontSize = Math.abs(s.value) || 10
      } else if (op === "Tm") {
        const yTok = operands[5]
        if (yTok?._tag === "Number") {
          const y = yTok.value
          if (lastY !== undefined && Math.abs(y - lastY) > fontSize * 0.45) {
            flushLine()
          }
          lastY = y
        }
      } else if (op === "Td" || op === "TD") {
        const ty = operands[1]
        if (ty?._tag === "Number" && Math.abs(ty.value) > fontSize * 0.45) {
          flushLine()
          if (lastY !== undefined) lastY += ty.value
        }
      } else if (op === "T*") {
        flushLine()
      } else if (op === "Tj") {
        const arg = operands[0]
        if (arg?._tag === "Bytes") {
          const cmap = currentFont === undefined ? undefined : cmaps.get(currentFont)
          emitText(decodeStringBytes(arg.bytes, cmap))
        }
      } else if (op === "'" || op === "\"") {
        flushLine()
        const arg = operands[operands.length - 1]
        if (arg?._tag === "Bytes") {
          const cmap = currentFont === undefined ? undefined : cmaps.get(currentFont)
          emitText(decodeStringBytes(arg.bytes, cmap))
        }
      } else if (op === "TJ") {
        const arr = operands[0]
        if (arr?._tag === "Array") {
          const cmap = currentFont === undefined ? undefined : cmaps.get(currentFont)
          let run = ""
          for (const item of arr.items) {
            if (item._tag === "Bytes") {
              run += decodeStringBytes(item.bytes, cmap)
            } else if (item._tag === "Number" && item.value < -150) {
              if (run.length > 0 && !Str.endsWith(" ")(run)) run += " "
            }
          }
          emitText(run)
        }
      }
      operands = []
    }

    flushLine()
    return Arr.join(lines, "\n")
  })
