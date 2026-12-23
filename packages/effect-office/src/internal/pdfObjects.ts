import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Context from "effect/Context"
import * as Effect from "effect/Effect"
import * as Hex from "effect/encoding/Hex"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Predicate from "effect/Predicate"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import { Encrypted, OfficeError, Unsupported } from "../OfficeError.ts"
import {
  computeEncryptionKey,
  decryptBytes,
  type PdfCipherMode,
  type PdfEncryptionInfo,
  resolveV5FileKey,
  verifyUserPassword
} from "./pdfCrypto.ts"
import { binaryStringToBytes, bytesToBinaryString, utf16beDecode, utf8Decode, winAnsiDecode } from "./text.ts"

/** How much a file may make the reader do, so a small hostile file cannot exhaust the process. */
export interface ReadLimits {
  readonly maxStreamBytes: number
  readonly maxPageItems: number
}

export const ReadLimits: Context.Reference<ReadLimits> = Context.Reference("@jpowersdev/effect-office/Pdf/ReadLimits", {
  defaultValue: () => ({ maxStreamBytes: 256 * 1024 * 1024, maxPageItems: 1_000_000 })
})

const pdfStringToBytes = (s: PdfString): Uint8Array => {
  if (s.hex === true) {
    const clean = Str.replaceAll(/\s+/g, "")(s.value)
    const padded = clean.length % 2 === 1 ? `${clean}0` : clean
    const decoded = Hex.decode(padded)
    return Result.isSuccess(decoded) ? decoded.success : new Uint8Array(0)
  }
  return binaryStringToBytes(s.value)
}

export interface PdfName {
  readonly _tag: "Name"
  readonly value: string
}

export interface PdfString {
  readonly _tag: "String"
  readonly value: string
  readonly hex?: boolean | undefined
}

export interface PdfRef {
  readonly _tag: "Ref"
  readonly id: number
  readonly gen: number
}

export interface PdfArray {
  readonly _tag: "Array"
  readonly items: ReadonlyArray<PdfValue>
}

export interface PdfDict {
  readonly _tag: "Dict"
  readonly entries: ReadonlyMap<string, PdfValue>
}

export interface PdfStream {
  readonly _tag: "Stream"
  readonly dict: PdfDict
  readonly data: Uint8Array
}

export type PdfValue = null | boolean | number | PdfName | PdfString | PdfRef | PdfArray | PdfDict | PdfStream

export const pdfName = (value: string): PdfName => ({ _tag: "Name", value })
export const pdfString = (value: string, hex = false): PdfString => ({ _tag: "String", value, hex })

export const pdfTextString = (value: string): PdfString => {
  let ascii = true
  for (let i = 0; i < value.length; i++) {
    const code = Option.getOrElse(Str.charCodeAt(i)(value), () => 0)
    if (code > 0x7f) {
      ascii = false
      break
    }
  }
  if (ascii) return pdfString(value)
  let hex = "FEFF"
  for (let i = 0; i < value.length; i++) {
    const code = Option.getOrElse(Str.charCodeAt(i)(value), () => 0)
    hex += Str.padStart(4, "0")(Str.toUpperCase(code.toString(16)))
  }
  return pdfString(hex, true)
}
export const pdfRef = (id: number, gen = 0): PdfRef => ({ _tag: "Ref", id, gen })
export const pdfArray = (items: ReadonlyArray<PdfValue>): PdfArray => ({ _tag: "Array", items })
export const pdfDict = (entries: ReadonlyArray<readonly [string, PdfValue]>): PdfDict => ({
  _tag: "Dict",
  entries: new Map(entries)
})
export const pdfStream = (entries: ReadonlyArray<readonly [string, PdfValue]>, data: Uint8Array): PdfStream => ({
  _tag: "Stream",
  dict: pdfDict([...entries, ["Length", data.length]]),
  data
})

const isPdfObject = (v: PdfValue | undefined): v is PdfName | PdfString | PdfArray | PdfDict | PdfStream | PdfRef =>
  Predicate.isObject(v)

export const isDict = (v: PdfValue | undefined): v is PdfDict => Predicate.isTagged(v, "Dict")
export const isArray = (v: PdfValue | undefined): v is PdfArray => Predicate.isTagged(v, "Array")
export const isRef = (v: PdfValue | undefined): v is PdfRef => Predicate.isTagged(v, "Ref")
export const isName = (v: PdfValue | undefined): v is PdfName => Predicate.isTagged(v, "Name")
export const isStream = (v: PdfValue | undefined): v is PdfStream => Predicate.isTagged(v, "Stream")
export const isString = (v: PdfValue | undefined): v is PdfString => Predicate.isTagged(v, "String")

/** Decodes a PDF literal or hex string (UTF-16BE BOM, UTF-8 BOM, or PDFDocEncoding/WinAnsi) to a JS string. */
export const decodePdfString = (str: PdfString): string => {
  let raw: Uint8Array
  if (str.hex === true) {
    const clean = Str.replaceAll(/\s+/g, "")(str.value)
    const padded = clean.length % 2 === 1 ? `${clean}0` : clean
    const decoded = Hex.decode(padded)
    if (Result.isFailure(decoded)) return str.value
    raw = decoded.success
  } else {
    raw = binaryStringToBytes(str.value)
  }
  if (raw.length >= 2 && raw[0] === 0xfe && raw[1] === 0xff) {
    return utf16beDecode(raw.subarray(2))
  }
  if (raw.length >= 3 && raw[0] === 0xef && raw[1] === 0xbb && raw[2] === 0xbf) {
    return utf8Decode(raw.subarray(3))
  }
  return winAnsiDecode(raw)
}

const latin1Encode = binaryStringToBytes

const escapePdfString = (value: string): string => {
  let out = ""
  for (let i = 0; i < value.length; i++) {
    const ch = value[i]!
    if (ch === "\\" || ch === "(" || ch === ")") out += `\\${ch}`
    else if (ch === "\n") out += "\\n"
    else if (ch === "\r") out += "\\r"
    else if (ch === "\t") out += "\\t"
    else out += ch
  }
  return out
}

const serializeValue = (value: PdfValue, chunks: Array<Uint8Array>): void => {
  if (value === null) {
    chunks.push(latin1Encode("null"))
  } else if (typeof value === "boolean") {
    chunks.push(latin1Encode(value ? "true" : "false"))
  } else if (typeof value === "number") {
    const text = Number.isInteger(value) ? String(value) : String(Number(value.toFixed(4)))
    chunks.push(latin1Encode(text))
  } else if (value._tag === "Name") {
    chunks.push(latin1Encode(`/${value.value}`))
  } else if (value._tag === "String") {
    chunks.push(latin1Encode(value.hex === true ? `<${value.value}>` : `(${escapePdfString(value.value)})`))
  } else if (value._tag === "Ref") {
    chunks.push(latin1Encode(`${value.id} ${value.gen} R`))
  } else if (value._tag === "Array") {
    chunks.push(latin1Encode("["))
    for (let i = 0; i < value.items.length; i++) {
      if (i > 0) chunks.push(latin1Encode(" "))
      serializeValue(value.items[i]!, chunks)
    }
    chunks.push(latin1Encode("]"))
  } else if (value._tag === "Dict") {
    chunks.push(latin1Encode("<<"))
    for (const [key, item] of value.entries) {
      chunks.push(latin1Encode(` /${key} `))
      serializeValue(item, chunks)
    }
    chunks.push(latin1Encode(" >>"))
  } else {
    const dict = new Map(value.dict.entries)
    dict.set("Length", value.data.length)
    serializeValue({ _tag: "Dict", entries: dict }, chunks)
    chunks.push(latin1Encode("\nstream\n"))
    chunks.push(value.data)
    chunks.push(latin1Encode("\nendstream"))
  }
}

/** Writes a complete PDF 1.4 file with deterministic object numbering and xref offsets. */
export const writePdf = (
  objects: ReadonlyMap<number, PdfValue>,
  rootId: number,
  infoId?: number
): Uint8Array => {
  const ids = Arr.sort(Arr.fromIterable(objects.keys()), Num.Order)
  const maxId = ids.length === 0 ? 0 : ids[ids.length - 1]!
  const chunks: Array<Uint8Array> = [
    new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34, 0x0a, 0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a])
  ]
  let offset = chunks[0]!.length
  const offsets = new Map<number, number>()

  for (const id of ids) {
    offsets.set(id, offset)
    const objChunks: Array<Uint8Array> = [latin1Encode(`${id} 0 obj\n`)]
    serializeValue(objects.get(id)!, objChunks)
    objChunks.push(latin1Encode("\nendobj\n"))
    const part = Bytes.concat(objChunks)
    chunks.push(part)
    offset += part.length
  }

  const xrefOffset = offset
  const xrefLines: Array<string> = [`xref`, `0 ${maxId + 1}`, `0000000000 65535 f `]
  for (let id = 1; id <= maxId; id++) {
    const pos = offsets.get(id)
    xrefLines.push(
      pos === undefined
        ? `0000000000 65535 f `
        : `${Str.padStart(10, "0")(String(pos))} 00000 n `
    )
  }
  const trailerEntries: Array<readonly [string, PdfValue]> = [
    ["Size", maxId + 1],
    ["Root", pdfRef(rootId)]
  ]
  if (infoId !== undefined) trailerEntries.push(["Info", pdfRef(infoId)])
  const trailerChunks: Array<Uint8Array> = [latin1Encode(`${Arr.join(xrefLines, "\n")}\ntrailer\n`)]
  serializeValue(pdfDict(trailerEntries), trailerChunks)
  trailerChunks.push(latin1Encode(`\nstartxref\n${xrefOffset}\n%%EOF\n`))
  chunks.push(Bytes.concat(trailerChunks))
  return Bytes.concat(chunks)
}

// -- Parser -----------------------------------------------------------------

export const isPdfWhitespace = (b: number): boolean =>
  b === 0x00 || b === 0x09 || b === 0x0a || b === 0x0c || b === 0x0d || b === 0x20

export const isPdfDelimiter = (b: number): boolean =>
  b === 0x28 || b === 0x29 || b === 0x3c || b === 0x3e || b === 0x5b || b === 0x5d ||
  b === 0x7b || b === 0x7d || b === 0x2f || b === 0x25

/** Reads a PDF literal string starting at the opening `(` byte, returning the unescaped bytes and next position. */
export const readPdfLiteralBytes = (bytes: Uint8Array, openParenPos: number): readonly [Uint8Array, number] => {
  let pos = openParenPos + 1
  let depth = 1
  const out: Array<number> = []
  while (pos < bytes.length && depth > 0) {
    const b = bytes[pos++]!
    if (b === 0x5c && pos < bytes.length) {
      const next = bytes[pos++]!
      if (next === 0x6e) out.push(0x0a)
      else if (next === 0x72) out.push(0x0d)
      else if (next === 0x74) out.push(0x09)
      else if (next === 0x62) out.push(0x08)
      else if (next === 0x66) out.push(0x0c)
      else if (Num.between(next, { minimum: 0x30, maximum: 0x37 })) {
        let oct = String.fromCharCode(next)
        for (let k = 0; k < 2 && pos < bytes.length; k++) {
          const d = bytes[pos]!
          if (Num.between(d, { minimum: 0x30, maximum: 0x37 })) {
            oct += String.fromCharCode(d)
            pos++
          } else {
            break
          }
        }
        out.push(Number.parseInt(oct, 8) & 0xff)
      } else if (next === 0x0d || next === 0x0a) {
        // A backslash before an end of line continues the string onto the next line.
        if (next === 0x0d && bytes[pos] === 0x0a) pos++
      } else out.push(next)
    } else if (b === 0x0d) {
      // An unescaped end of line (CR, LF or CR LF) reads as a single LF.
      if (bytes[pos] === 0x0a) pos++
      out.push(0x0a)
    } else if (b === 0x28) {
      depth++
      out.push(b)
    } else if (b === 0x29) {
      depth--
      if (depth > 0) out.push(b)
    } else {
      out.push(b)
    }
  }
  return [new Uint8Array(out), pos] as const
}

class Scanner {
  pos: number
  readonly bytes: Uint8Array
  constructor(bytes: Uint8Array, pos = 0) {
    this.bytes = bytes
    this.pos = pos
  }

  skipSpace(): void {
    while (this.pos < this.bytes.length) {
      const b = this.bytes[this.pos]!
      if (isPdfWhitespace(b)) {
        this.pos++
      } else if (b === 0x25) {
        while (this.pos < this.bytes.length && this.bytes[this.pos] !== 0x0a && this.bytes[this.pos] !== 0x0d) {
          this.pos++
        }
      } else {
        break
      }
    }
  }

  readWord(): string {
    this.skipSpace()
    const start = this.pos
    while (
      this.pos < this.bytes.length && !isPdfWhitespace(this.bytes[this.pos]!) && !isPdfDelimiter(this.bytes[this.pos]!)
    ) {
      this.pos++
    }
    let out = ""
    for (let i = start; i < this.pos; i++) out += String.fromCharCode(this.bytes[i]!)
    return out
  }

  readValue(depth = 0): PdfValue {
    if (depth > 128) {
      throw OfficeError.make({ reason: Unsupported.make({ message: "PDF object nesting exceeds maximum depth" }) })
    }
    this.skipSpace()
    if (this.pos >= this.bytes.length) return null
    const b = this.bytes[this.pos]!
    if (b === 0x2f) {
      this.pos++
      const name = this.readWord()
      return pdfName(name)
    }
    if (b === 0x28) {
      return this.readLiteralString()
    }
    if (b === 0x3c) {
      if (this.bytes[this.pos + 1] === 0x3c) return this.readDict(depth + 1)
      return this.readHexString()
    }
    if (b === 0x5b) {
      this.pos++
      const items: Array<PdfValue> = []
      while (this.pos < this.bytes.length) {
        this.skipSpace()
        if (this.pos >= this.bytes.length) break
        if (this.bytes[this.pos] === 0x5d) {
          this.pos++
          break
        }
        const before = this.pos
        items.push(this.readValue(depth + 1))
        if (this.pos <= before) this.pos = before + 1
      }
      return pdfArray(items)
    }
    const word = this.readWord()
    if (word.length === 0) {
      if (this.pos < this.bytes.length) this.pos++
      return null
    }
    if (word === "true") return true
    if (word === "false") return false
    if (word === "null") return null
    const parsedNum = word.length > 0 ? Num.parse(word) : Option.none()
    if (Option.isSome(parsedNum)) {
      const num = parsedNum.value
      if (Number.isInteger(num) && num >= 0) {
        const saved = this.pos
        const genWord = this.readWord()
        const gen = Number(genWord)
        if (Number.isInteger(gen) && gen >= 0 && genWord.length > 0) {
          const rWord = this.readWord()
          if (rWord === "R") return pdfRef(num, gen)
        }
        this.pos = saved
      }
      return num
    }
    return pdfName(word)
  }

  readLiteralString(): PdfString {
    const [raw, nextPos] = readPdfLiteralBytes(this.bytes, this.pos)
    this.pos = nextPos
    let out = ""
    for (let i = 0; i < raw.length; i++) out += String.fromCharCode(raw[i]!)
    return pdfString(out, false)
  }

  readHexString(): PdfString {
    this.pos++
    let out = ""
    while (this.pos < this.bytes.length && this.bytes[this.pos] !== 0x3e) {
      const b = this.bytes[this.pos++]!
      if (!isPdfWhitespace(b)) out += String.fromCharCode(b)
    }
    if (this.bytes[this.pos] === 0x3e) this.pos++
    return pdfString(out, true)
  }

  readDict(depth = 0): PdfDict {
    if (depth > 128) {
      throw OfficeError.make({ reason: Unsupported.make({ message: "PDF object nesting exceeds maximum depth" }) })
    }
    this.pos += 2
    const entries = new Map<string, PdfValue>()
    while (this.pos < this.bytes.length) {
      this.skipSpace()
      if (this.pos >= this.bytes.length) break
      if (this.bytes[this.pos] === 0x3e && this.bytes[this.pos + 1] === 0x3e) {
        this.pos += 2
        break
      }
      const before = this.pos
      const key = this.readValue(depth + 1)
      if (!isName(key)) break
      const val = this.readValue(depth + 1)
      entries.set(key.value, val)
      if (this.pos <= before) this.pos = before + 1
    }
    return { _tag: "Dict", entries }
  }
}

export interface ParsedPdf {
  readonly objects: ReadonlyMap<number, PdfValue>
  readonly rootId: number
  readonly infoId?: number | undefined
}

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })
const encrypted = (message: string, passwordGiven: boolean) =>
  OfficeError.make({ reason: Encrypted.make({ message, passwordGiven }) })

const findLastAscii = (bytes: Uint8Array, needle: string): number => {
  const target = latin1Encode(needle)
  const n = target.length
  outer: for (let i = bytes.length - n; i >= 0; i--) {
    for (let j = 0; j < n; j++) {
      if (bytes[i + j] !== target[j]) continue outer
    }
    return i
  }
  return -1
}

const endstream = latin1Encode("endstream")

const endsStream = (bytes: Uint8Array, offset: number): boolean => {
  let at = offset
  while (at < bytes.length && isPdfWhitespace(bytes[at]!)) at++
  return at < bytes.length && endstream.every((byte, i) => bytes[at + i] === byte)
}

const scanStreamLength = (bytes: Uint8Array, start: number): number => {
  let end = start
  while (
    end < bytes.length && !(bytes[end] === endstream[0] && endstream.every((byte, i) => bytes[end + i] === byte))
  ) {
    end++
  }
  if (end > start && bytes[end - 1] === 0x0a) end--
  if (end > start && bytes[end - 1] === 0x0d) end--
  return end - start
}

const parseObjectAt = (bytes: Uint8Array, offset: number, resolveLength?: (ref: PdfRef) => number): PdfValue => {
  const scanner = new Scanner(bytes, offset)
  scanner.readWord()
  scanner.readWord()
  const kw = scanner.readWord()
  if (kw !== "obj") return null
  const value = scanner.readValue()
  const saved = scanner.pos
  const next = scanner.readWord()
  if (next === "stream" && isDict(value)) {
    while (bytes[scanner.pos] === 0x20 || bytes[scanner.pos] === 0x09) scanner.pos++
    if (bytes[scanner.pos] === 0x0d && bytes[scanner.pos + 1] === 0x0a) scanner.pos += 2
    else if (bytes[scanner.pos] === 0x0a || bytes[scanner.pos] === 0x0d) scanner.pos += 1
    const lenVal = value.entries.get("Length")
    const start = scanner.pos
    const stated = typeof lenVal === "number"
      ? lenVal
      : isRef(lenVal) && resolveLength !== undefined
      ? resolveLength(lenVal)
      : -1
    // Some files state a wrong length, so it counts only when the stream does end there
    const length = stated >= 0 && endsStream(bytes, start + stated) ? stated : scanStreamLength(bytes, start)
    const data = bytes.slice(start, start + length)
    return { _tag: "Stream", dict: value, data }
  }
  scanner.pos = saved
  return value
}

const readBigEndian = (bytes: Uint8Array, offset: number, width: number): number => {
  let value = 0
  for (let i = 0; i < width; i++) value = value * 256 + bytes[offset + i]!
  return value
}

const unfilterPngRows = (raw: Uint8Array, rowBytes: number, bpp: number): Uint8Array => {
  const rows = Math.floor(raw.length / (rowBytes + 1))
  const out = new Uint8Array(rows * rowBytes)
  for (let y = 0; y < rows; y++) {
    const filter = raw[y * (rowBytes + 1)]!
    const srcRow = y * (rowBytes + 1) + 1
    const dstRow = y * rowBytes
    for (let x = 0; x < rowBytes; x++) {
      const val = raw[srcRow + x]!
      const a = x >= bpp ? out[dstRow + x - bpp]! : 0
      const b = y > 0 ? out[dstRow - rowBytes + x]! : 0
      const c = x >= bpp && y > 0 ? out[dstRow - rowBytes + x - bpp]! : 0
      let next = val
      if (filter === 1) next = (val + a) & 0xff
      else if (filter === 2) next = (val + b) & 0xff
      else if (filter === 3) next = (val + ((a + b) >> 1)) & 0xff
      else if (filter === 4) next = (val + paeth(a, b, c)) & 0xff
      out[dstRow + x] = next
    }
  }
  return out
}

const ascii85Decode = (bytes: Uint8Array): Uint8Array => {
  const out: Array<number> = []
  const group: Array<number> = []
  let i = bytes[0] === 0x3c && bytes[1] === 0x7e ? 2 : 0
  const flush = (count: number) => {
    let value = 0
    for (let k = 0; k < 5; k++) value = value * 85 + (group[k] ?? 84)
    for (let k = 0; k < count - 1; k++) out.push((value >>> (24 - 8 * k)) & 0xff)
  }
  for (; i < bytes.length; i++) {
    const b = bytes[i]!
    if (b === 0x7e) break
    if (isPdfWhitespace(b)) continue
    if (b === 0x7a && group.length === 0) {
      out.push(0, 0, 0, 0)
      continue
    }
    if (!Num.between(b, { minimum: 0x21, maximum: 0x75 })) continue
    group.push(b - 0x21)
    if (group.length === 5) {
      flush(5)
      group.length = 0
    }
  }
  if (group.length > 1) flush(group.length)
  return new Uint8Array(out)
}

const asciiHexDecode = (bytes: Uint8Array): Uint8Array => {
  const out: Array<number> = []
  let high: number | undefined
  for (const b of bytes) {
    if (b === 0x3e) break
    const digit = Number.parseInt(String.fromCharCode(b), 16)
    if (Number.isNaN(digit)) continue
    if (high === undefined) {
      high = digit
    } else {
      out.push(high * 16 + digit)
      high = undefined
    }
  }
  if (high !== undefined) out.push(high * 16)
  return new Uint8Array(out)
}

const lzwDecode = (bytes: Uint8Array, earlyChange: number, limit: number): Uint8Array => {
  const out: Array<number> = []
  let table: Array<ReadonlyArray<number>> = []
  const reset = () => {
    table = []
    for (let i = 0; i < 256; i++) table.push([i])
    table.push([], [])
  }
  reset()
  let codeLength = 9
  let bitBuffer = 0
  let bitCount = 0
  let previous: ReadonlyArray<number> | undefined
  for (const b of bytes) {
    bitBuffer = ((bitBuffer << 8) | b) >>> 0
    bitCount += 8
    while (bitCount >= codeLength) {
      const code = (bitBuffer >>> (bitCount - codeLength)) & ((1 << codeLength) - 1)
      bitCount -= codeLength
      if (code === 257) return new Uint8Array(out)
      if (code === 256) {
        reset()
        codeLength = 9
        previous = undefined
        continue
      }
      const entry = code < table.length
        ? table[code]!
        : previous === undefined
        ? []
        : [...previous, previous[0]!]
      for (const value of entry) out.push(value)
      if (out.length > limit) return new Uint8Array(out)
      if (previous !== undefined && entry.length > 0) table.push([...previous, entry[0]!])
      previous = entry
      if (table.length + earlyChange >= 1 << codeLength && codeLength < 12) codeLength++
    }
  }
  return new Uint8Array(out)
}

const runLengthDecode = (bytes: Uint8Array): Uint8Array => {
  const out: Array<number> = []
  let i = 0
  while (i < bytes.length) {
    const length = bytes[i++]!
    if (length === 128) break
    if (length < 128) {
      for (let k = 0; k <= length && i < bytes.length; k++) out.push(bytes[i++]!)
    } else if (i < bytes.length) {
      const value = bytes[i++]!
      for (let k = 0; k < 257 - length; k++) out.push(value)
    }
  }
  return new Uint8Array(out)
}

const streamTooLarge = (limit: number) =>
  unsupported(`A PDF stream decodes to more than ${limit} bytes. Raise Pdf.ReadLimits to read it`)

const inflateUpTo = (
  bytes: Uint8Array,
  format: "deflate" | "deflate-raw",
  limit: number
): Effect.Effect<{ readonly data: Uint8Array; readonly damaged: boolean }, OfficeError> =>
  Effect.gen(function*() {
    const reader = new Blob([new Uint8Array(bytes)]).stream().pipeThrough(new DecompressionStream(format)).getReader()
    const chunks: Array<Uint8Array> = []
    let size = 0
    while (true) {
      const next = yield* Effect.tryPromise({ try: () => reader.read(), catch: () => "damaged" as const }).pipe(
        Effect.orElseSucceed(() => undefined)
      )
      if (next === undefined || next.value === undefined) {
        return { data: Bytes.concat(chunks), damaged: next === undefined }
      }
      size += next.value.length
      if (size > limit) {
        yield* Effect.promise(() => reader.cancel().catch(() => undefined))
        return yield* streamTooLarge(limit)
      }
      chunks.push(next.value)
    }
  })

/**
 * Inflates a stream as other readers do: a line break after the data, a wrong checksum or
 * a cut end does not lose the data that can be read.
 */
const inflateStream = (bytes: Uint8Array, limit: number): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    if (bytes.length === 0) return bytes
    const whole = yield* inflateUpTo(bytes, "deflate", limit)
    if (!whole.damaged) return whole.data
    // Without its header and checksum, the data itself says where it ends
    const raw = yield* inflateUpTo(bytes.subarray(2), "deflate-raw", limit)
    const best = raw.data.length > whole.data.length ? raw.data : whole.data
    return best.length > 0 ? best : yield* unsupported("A compressed PDF stream is damaged and cannot be read")
  })

export const decodeStreamData = (stream: PdfStream): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const { maxStreamBytes } = yield* ReadLimits
    const filter = stream.dict.entries.get("Filter")
    const filters: ReadonlyArray<string> = isName(filter)
      ? [filter.value]
      : isArray(filter)
      ? Arr.flatMap(filter.items, (item) => isName(item) ? [item.value] : [])
      : []
    const parmsVal = stream.dict.entries.get("DecodeParms")
    const parmsList: ReadonlyArray<PdfDict | undefined> = isDict(parmsVal)
      ? [parmsVal]
      : isArray(parmsVal)
      ? Arr.map(parmsVal.items, (item) => isDict(item) ? item : undefined)
      : []

    let data = stream.data
    for (const [index, name] of filters.entries()) {
      const parms = parmsList[index]
      if (name === "ASCII85Decode" || name === "A85") {
        data = ascii85Decode(data)
        continue
      }
      if (name === "ASCIIHexDecode" || name === "AHx") {
        data = asciiHexDecode(data)
        continue
      }
      if (name === "RunLengthDecode" || name === "RL") {
        data = runLengthDecode(data)
        if (data.length > maxStreamBytes) return yield* streamTooLarge(maxStreamBytes)
        continue
      }
      if (name === "LZWDecode" || name === "LZW") {
        const early = parms?.entries.get("EarlyChange")
        data = lzwDecode(data, typeof early === "number" ? early : 1, maxStreamBytes)
        if (data.length > maxStreamBytes) return yield* streamTooLarge(maxStreamBytes)
      } else if (name === "FlateDecode" || name === "Fl") {
        data = yield* inflateStream(data, maxStreamBytes)
      } else {
        return yield* unsupported(`Unsupported PDF stream filter /${name}`)
      }
      const predictorVal = parms?.entries.get("Predictor")
      const predictor = typeof predictorVal === "number" ? predictorVal : 1
      if (predictor >= 10) {
        const columnsVal = parms?.entries.get("Columns")
        const colorsVal = parms?.entries.get("Colors")
        const bpcVal = parms?.entries.get("BitsPerComponent")
        const columns = typeof columnsVal === "number" ? columnsVal : 1
        const colors = typeof colorsVal === "number" ? colorsVal : 1
        const bpc = typeof bpcVal === "number" ? bpcVal : 8
        const bpp = Math.max(1, Math.ceil((colors * bpc) / 8))
        const rowBytes = Math.ceil((columns * colors * bpc) / 8)
        data = unfilterPngRows(data, rowBytes, bpp)
      } else if (predictor !== 1) {
        return yield* unsupported(`Unsupported PDF stream predictor ${predictor}`)
      }
    }
    return data
  })

/** Replaces references in a stream's filters, which are read without the file's other objects. */
const withDirectFilters = (objects: ReadonlyMap<number, PdfValue>, stream: PdfStream): PdfStream => {
  const direct = (value: PdfValue | undefined, depth: number): PdfValue | undefined => {
    if (depth > 4) return value
    if (isRef(value)) return direct(objects.get(value.id), depth + 1)
    if (isArray(value)) return pdfArray(Arr.map(value.items, (item) => direct(item, depth + 1) ?? null))
    if (isDict(value)) {
      return {
        _tag: "Dict",
        entries: new Map(Arr.map([...value.entries], ([k, v]) => [k, direct(v, depth + 1) ?? null]))
      }
    }
    return value
  }
  const hasRef = (value: PdfValue | undefined): boolean =>
    isRef(value) || (isArray(value) && Arr.some(value.items, hasRef)) ||
    (isDict(value) && Arr.some([...value.entries.values()], hasRef))
  const keys = Arr.filter(["Filter", "DecodeParms"], (key) => hasRef(stream.dict.entries.get(key)))
  if (keys.length === 0) return stream
  const entries = new Map(stream.dict.entries)
  for (const key of keys) entries.set(key, direct(entries.get(key), 0) ?? null)
  return { ...stream, dict: { _tag: "Dict", entries } }
}

const parseXrefStreamEntries = (
  stream: PdfStream,
  offsets: Map<number, number>,
  compressed: Map<number, readonly [number, number]>,
  seen: Set<number>
): Effect.Effect<void, OfficeError> =>
  Effect.gen(function*() {
    const wVal = stream.dict.entries.get("W")
    if (!isArray(wVal) || wVal.items.length < 3) {
      return yield* unsupported("PDF cross-reference stream is missing valid /W")
    }
    const [w0, w1, w2] = wVal.items
    if (typeof w0 !== "number" || typeof w1 !== "number" || typeof w2 !== "number") {
      return yield* unsupported("PDF cross-reference stream /W entries must be integers")
    }
    const entrySize = w0 + w1 + w2
    if (entrySize <= 0) return yield* unsupported("PDF cross-reference stream has zero entry width")

    const sizeVal = stream.dict.entries.get("Size")
    const totalSize = typeof sizeVal === "number" ? sizeVal : 0
    const indexVal = stream.dict.entries.get("Index")
    const sections: Array<readonly [number, number]> = []
    if (isArray(indexVal) && indexVal.items.length >= 2) {
      for (let i = 0; i + 1 < indexVal.items.length; i += 2) {
        const start = indexVal.items[i]
        const count = indexVal.items[i + 1]
        if (typeof start === "number" && typeof count === "number") sections.push([start, count])
      }
    } else {
      sections.push([0, totalSize])
    }

    const decoded = yield* decodeStreamData(stream)
    let pos = 0
    for (const [startId, count] of sections) {
      for (let i = 0; i < count && pos + entrySize <= decoded.length; i++) {
        const type = w0 === 0 ? 1 : readBigEndian(decoded, pos, w0)
        const field1 = w1 === 0 ? 0 : readBigEndian(decoded, pos + w0, w1)
        const field2 = w2 === 0 ? 0 : readBigEndian(decoded, pos + w0 + w1, w2)
        pos += entrySize
        const id = startId + i
        if (seen.has(id)) continue
        seen.add(id)
        if (type === 1) offsets.set(id, field1)
        else if (type === 2) compressed.set(id, [field1, field2])
      }
    }
  })

/** Scans raw PDF bytes for `N G obj` definitions and the final `trailer` dictionary when xref offsets are damaged. */
const scanIndirectObjects = (
  bytes: Uint8Array
): { readonly offsets: Map<number, number>; readonly trailer: PdfDict | undefined } => {
  const offsets = new Map<number, number>()
  const text = bytesToBinaryString(bytes)
  for (const match of Str.matchAll(/(?:^|[\r\n])\s*(\d+)\s+(\d+)\s+obj(?=[\s\r\n<[/(])/g)(text)) {
    const id = Number(match[1])
    if (Number.isInteger(id) && id > 0) {
      const start = (match.index ?? 0) + (match[0].length - Str.trimStart(match[0]).length)
      offsets.set(id, start)
    }
  }
  let trailer: PdfDict | undefined
  const trailerPos = findLastAscii(bytes, "trailer")
  if (trailerPos >= 0) {
    const sc = new Scanner(bytes, trailerPos + 7)
    const val = sc.readValue()
    if (isDict(val)) trailer = val
  }
  return { offsets, trailer }
}

/** Parses a PDF file, supporting classic xref tables, PDF 1.5+ xref streams, `/ObjStm` object streams, and optional standard password decryption. */
export const parsePdf = (
  bytes: Uint8Array,
  options?: { readonly password?: string | undefined }
): Effect.Effect<ParsedPdf, OfficeError> =>
  Effect.gen(function*() {
    if (bytes.length < 8 || bytes[0] !== 0x25 || bytes[1] !== 0x50 || bytes[2] !== 0x44 || bytes[3] !== 0x46) {
      return yield* unsupported("Input is not a PDF file")
    }
    const startXrefPos = findLastAscii(bytes, "startxref")
    if (startXrefPos < 0) return yield* unsupported("PDF is missing startxref")
    const startScanner = new Scanner(bytes, startXrefPos + 9)
    const firstXref = Number(startScanner.readWord())
    if (!Number.isInteger(firstXref) || firstXref < 0 || firstXref >= bytes.length) {
      return yield* unsupported("PDF has an invalid startxref offset")
    }

    const offsets = new Map<number, number>()
    const compressed = new Map<number, readonly [number, number]>()
    const seen = new Set<number>()
    let trailer: PdfDict | undefined
    const visited = new Set<number>()
    const queue: Array<number> = [firstXref]
    let xrefDamaged = false

    while (queue.length > 0) {
      const xrefPos = queue.shift()!
      if (visited.has(xrefPos) || xrefPos < 0 || xrefPos >= bytes.length) continue
      visited.add(xrefPos)
      const sc = new Scanner(bytes, xrefPos)
      const kw = sc.readWord()
      if (kw === "xref") {
        while (sc.pos < bytes.length) {
          const token = sc.readWord()
          if (token === "trailer" || token.length === 0) break
          const startId = Number(token)
          const count = Number(sc.readWord())
          if (!Number.isInteger(startId) || !Number.isInteger(count)) break
          for (let i = 0; i < count; i++) {
            const entryOffset = Number(sc.readWord())
            sc.readWord() // gen
            const state = sc.readWord()
            const id = startId + i
            if (!seen.has(id)) {
              seen.add(id)
              if (state === "n") offsets.set(id, entryOffset)
            }
          }
        }
        const nextTrailer = sc.readValue()
        if (!isDict(nextTrailer)) {
          xrefDamaged = true
          break
        }
        if (trailer === undefined) trailer = nextTrailer
        const xrefStm = nextTrailer.entries.get("XRefStm")
        if (typeof xrefStm === "number") queue.push(xrefStm)
        const prev = nextTrailer.entries.get("Prev")
        if (typeof prev === "number") queue.push(prev)
      } else {
        const obj = parseObjectAt(bytes, xrefPos)
        const objType = isStream(obj) ? obj.dict.entries.get("Type") : undefined
        if (!isStream(obj) || !isName(objType) || objType.value !== "XRef") {
          xrefDamaged = true
          break
        }
        yield* parseXrefStreamEntries(obj, offsets, compressed, seen)
        if (trailer === undefined) trailer = obj.dict
        const prev = obj.dict.entries.get("Prev")
        if (typeof prev === "number") queue.push(prev)
      }
    }

    if (xrefDamaged || trailer === undefined) {
      const scanned = scanIndirectObjects(bytes)
      if (scanned.trailer === undefined) {
        return yield* unsupported("PDF has an invalid cross-reference table or stream")
      }
      trailer = scanned.trailer
      offsets.clear()
      for (const [id, pos] of scanned.offsets) offsets.set(id, pos)
    }

    const encryptEntry = trailer.entries.get("Encrypt")
    const rootRef = trailer.entries.get("Root")
    if (!isRef(rootRef)) return yield* unsupported("PDF trailer is missing /Root")
    const infoRef = trailer.entries.get("Info")

    const resolveLength = (ref: PdfRef): number => {
      const pos = offsets.get(ref.id)
      if (pos === undefined) return -1
      const val = parseObjectAt(bytes, pos)
      return typeof val === "number" ? val : -1
    }

    const objects = new Map<number, PdfValue>()
    for (const [id, pos] of offsets) {
      objects.set(id, parseObjectAt(bytes, pos, resolveLength))
    }
    if (!objects.has(rootRef.id) || objects.get(rootRef.id) === null) {
      const scanned = scanIndirectObjects(bytes)
      for (const [id, pos] of scanned.offsets) {
        if (!objects.has(id) || objects.get(id) === null) {
          offsets.set(id, pos)
          objects.set(id, parseObjectAt(bytes, pos, resolveLength))
        }
      }
    }

    if (encryptEntry !== undefined) {
      const encryptObjId = isRef(encryptEntry) ? encryptEntry.id : -1
      const encDict = isRef(encryptEntry) ? objects.get(encryptEntry.id) : encryptEntry
      if (!isDict(encDict)) return yield* unsupported("Invalid PDF /Encrypt dictionary")
      const filter = encDict.entries.get("Filter")
      if (!isName(filter) || filter.value !== "Standard") {
        return yield* encrypted(
          `The PDF is locked with the ${
            isName(filter) ? filter.value : "unknown"
          } security handler; only passwords (the Standard handler) are supported`,
          options?.password !== undefined
        )
      }
      const vVal = encDict.entries.get("V")
      const rVal = encDict.entries.get("R")
      const oVal = encDict.entries.get("O")
      const uVal = encDict.entries.get("U")
      const pVal = encDict.entries.get("P")
      const lenVal = encDict.entries.get("Length")
      if (
        typeof vVal !== "number" ||
        typeof rVal !== "number" ||
        !isString(oVal) ||
        !isString(uVal) ||
        typeof pVal !== "number" ||
        (vVal !== 1 && vVal !== 2 && vVal !== 4 && vVal !== 5) ||
        (vVal === 5 && rVal !== 5 && rVal !== 6)
      ) {
        return yield* unsupported("Unsupported PDF encryption version")
      }
      const idArr = trailer.entries.get("ID")
      const fileId = isArray(idArr) && isString(idArr.items[0])
        ? pdfStringToBytes(idArr.items[0])
        : new Uint8Array(0)
      const keyLengthBits = typeof lenVal === "number" ? lenVal : vVal === 1 ? 40 : vVal === 5 ? 256 : 128
      const encMetaVal = encDict.entries.get("EncryptMetadata")
      const encryptMetadata = encMetaVal !== false
      const cfVal = encDict.entries.get("CF")
      const stmFVal = encDict.entries.get("StmF")
      const strFVal = encDict.entries.get("StrF")
      const resolveCfMode = (
        filterName: PdfValue | undefined,
        requireDocOpen: boolean
      ): PdfCipherMode | undefined => {
        if (vVal < 4) return "rc4"
        if (filterName === undefined) return "none"
        if (!isName(filterName)) return undefined
        if (filterName.value === "Identity") return "none"
        if (!isDict(cfVal)) return undefined
        const cfEntry = cfVal.entries.get(filterName.value)
        if (!isDict(cfEntry)) return undefined
        const authEvent = cfEntry.entries.get("AuthEvent")
        if (authEvent !== undefined) {
          if (!isName(authEvent)) return undefined
          if (requireDocOpen && authEvent.value !== "DocOpen") return undefined
        }
        const cfm = cfEntry.entries.get("CFM")
        if (cfm === undefined) return "none"
        if (!isName(cfm)) return undefined
        if (cfm.value === "None") return "none"
        if (cfm.value === "V2") return vVal === 4 ? "rc4" : undefined
        if (cfm.value === "AESV2") return vVal === 4 ? "aes128" : undefined
        if (cfm.value === "AESV3") return vVal === 5 ? "aes256" : undefined
        return undefined
      }
      const stmMode = resolveCfMode(stmFVal, true)
      const strMode = resolveCfMode(strFVal, true)
      if (stmMode === undefined || strMode === undefined) {
        return yield* unsupported("Unsupported PDF crypt filter")
      }
      const oeVal = encDict.entries.get("OE")
      const ueVal = encDict.entries.get("UE")
      const permsVal = encDict.entries.get("Perms")
      if (vVal === 5) {
        if (oeVal !== undefined && !isString(oeVal)) {
          return yield* unsupported("Invalid PDF /OE entry")
        }
        if (ueVal !== undefined && !isString(ueVal)) {
          return yield* unsupported("Invalid PDF /UE entry")
        }
        if (permsVal !== undefined) {
          if (!isString(permsVal) || pdfStringToBytes(permsVal).length !== 16) {
            return yield* unsupported("Invalid PDF /Perms entry")
          }
        } else if (rVal === 6) {
          return yield* unsupported("PDF R6 encryption requires /Perms")
        }
      }
      const info: PdfEncryptionInfo = {
        v: vVal,
        r: rVal,
        keyLengthBytes: Math.floor(keyLengthBits / 8),
        o: pdfStringToBytes(oVal),
        u: pdfStringToBytes(uVal),
        ...(isString(oeVal) ? { oe: pdfStringToBytes(oeVal) } : {}),
        ...(isString(ueVal) ? { ue: pdfStringToBytes(ueVal) } : {}),
        ...(isString(permsVal) ? { perms: pdfStringToBytes(permsVal) } : {}),
        p: pVal,
        fileId,
        encryptMetadata,
        stmMode,
        strMode
      }
      const password = options?.password ?? ""
      let fileKey: Uint8Array
      if (vVal === 5) {
        const resolved = yield* resolveV5FileKey(info, password)
        if (resolved === undefined) {
          return yield* encrypted(
            options?.password === undefined ? "The PDF is encrypted and needs a password" : "The PDF password is wrong",
            options?.password !== undefined
          )
        }
        fileKey = resolved
      } else {
        fileKey = computeEncryptionKey(info, password)
        if (!verifyUserPassword(info, fileKey)) {
          return yield* encrypted(
            options?.password === undefined ? "The PDF is encrypted and needs a password" : "The PDF password is wrong",
            options?.password !== undefined
          )
        }
      }
      const resolveDirect = (v: PdfValue | undefined): PdfValue | undefined => isRef(v) ? objects.get(v.id) : v
      const decryptValue = (objId: number, value: PdfValue): Effect.Effect<PdfValue, OfficeError> =>
        Effect.gen(function*() {
          if (!isPdfObject(value)) return value
          switch (value._tag) {
            case "Name":
            case "Ref":
              return value
            case "String": {
              const plain = yield* decryptBytes(fileKey, objId, 0, pdfStringToBytes(value), strMode)
              return pdfString(bytesToBinaryString(plain))
            }
            case "Array": {
              const items = yield* Effect.forEach(value.items, (item) => decryptValue(objId, item), { concurrency: 1 })
              return { _tag: "Array", items }
            }
            case "Dict": {
              const entries = new Map<string, PdfValue>()
              for (const [k, v] of value.entries) {
                const decrypted = yield* decryptValue(objId, v)
                entries.set(k, decrypted)
              }
              return { _tag: "Dict", entries }
            }
            case "Stream": {
              const dictType = value.dict.entries.get("Type")
              if (
                isName(dictType) && (dictType.value === "XRef" || (!encryptMetadata && dictType.value === "Metadata"))
              ) {
                return value
              }
              const nextDict = (yield* decryptValue(objId, value.dict)) as PdfDict
              let effectiveMode = stmMode
              const rawFilter = resolveDirect(nextDict.entries.get("Filter"))
              const rawParms = resolveDirect(nextDict.entries.get("DecodeParms"))
              const hasLeadingCrypt = (isName(rawFilter) && rawFilter.value === "Crypt") ||
                (isArray(rawFilter) && rawFilter.items.length > 0 && isName(rawFilter.items[0]) &&
                  rawFilter.items[0].value === "Crypt")
              if (hasLeadingCrypt) {
                if (vVal < 4) {
                  return yield* unsupported("PDF /Crypt stream filter requires V >= 4")
                }
                const firstParms = isArray(rawFilter)
                  ? (isArray(rawParms) ? resolveDirect(rawParms.items[0]) : isDict(rawParms) ? rawParms : undefined)
                  : rawParms
                const cryptName = isDict(firstParms) ? firstParms.entries.get("Name") : undefined
                const resolvedCrypt = resolveCfMode(cryptName ?? pdfName("Identity"), false)
                if (resolvedCrypt === undefined) {
                  return yield* unsupported("Unsupported PDF stream /Crypt filter")
                }
                effectiveMode = resolvedCrypt
                const strippedEntries = new Map(nextDict.entries)
                if (isName(rawFilter)) {
                  strippedEntries.delete("Filter")
                  strippedEntries.delete("DecodeParms")
                } else if (isArray(rawFilter)) {
                  const restFilters = Arr.drop(rawFilter.items, 1)
                  if (restFilters.length === 0) {
                    strippedEntries.delete("Filter")
                    strippedEntries.delete("DecodeParms")
                  } else if (restFilters.length === 1) {
                    strippedEntries.set("Filter", restFilters[0]!)
                    if (isArray(rawParms)) {
                      const restParms = Arr.drop(rawParms.items, 1)
                      if (restParms.length > 0 && restParms[0] !== null) {
                        strippedEntries.set("DecodeParms", restParms[0]!)
                      } else {
                        strippedEntries.delete("DecodeParms")
                      }
                    } else if (isDict(rawParms)) {
                      strippedEntries.delete("DecodeParms")
                    }
                  } else {
                    strippedEntries.set("Filter", { _tag: "Array", items: restFilters })
                    if (isArray(rawParms)) {
                      strippedEntries.set("DecodeParms", { _tag: "Array", items: Arr.drop(rawParms.items, 1) })
                    } else if (isDict(rawParms)) {
                      strippedEntries.delete("DecodeParms")
                    }
                  }
                }
                const plain = yield* decryptBytes(fileKey, objId, 0, value.data, effectiveMode)
                return { _tag: "Stream", dict: { _tag: "Dict", entries: strippedEntries }, data: plain }
              }
              const plain = yield* decryptBytes(fileKey, objId, 0, value.data, effectiveMode)
              return { _tag: "Stream", dict: nextDict, data: plain }
            }
          }
        })
      for (const [id, val] of objects.entries()) {
        if (id === encryptObjId) continue
        const decrypted = yield* decryptValue(id, val)
        objects.set(id, decrypted)
      }
    }

    const objStmIds = new Set<number>()
    for (const [stmId] of compressed.values()) objStmIds.add(stmId)
    const { maxStreamBytes } = yield* ReadLimits
    let objectBytes = 0
    for (const stmId of objStmIds) {
      const stm = objects.get(stmId)
      if (!isStream(stm)) continue
      const nVal = stm.dict.entries.get("N")
      const firstVal = stm.dict.entries.get("First")
      if (typeof nVal !== "number" || typeof firstVal !== "number") continue
      const decoded = yield* decodeStreamData(stm)
      objectBytes += decoded.length
      if (objectBytes > maxStreamBytes) return yield* streamTooLarge(maxStreamBytes)
      const headerScanner = new Scanner(decoded, 0)
      const entries: Array<readonly [number, number]> = []
      for (let i = 0; i < nVal; i++) {
        const objId = Number(headerScanner.readWord())
        const relOffset = Number(headerScanner.readWord())
        if (Number.isInteger(objId) && Number.isInteger(relOffset)) entries.push([objId, relOffset])
      }
      for (const [index, [objId, relOffset]] of entries.entries()) {
        const expected = compressed.get(objId)
        if (expected === undefined || expected[0] !== stmId || expected[1] !== index) continue
        const objScanner = new Scanner(decoded, firstVal + relOffset)
        objects.set(objId, objScanner.readValue())
      }
    }

    for (const [id, value] of objects) {
      if (isStream(value)) objects.set(id, withDirectFilters(objects, value))
    }

    return {
      objects,
      rootId: rootRef.id,
      ...(isRef(infoRef) ? { infoId: infoRef.id } : {})
    }
  }).pipe(Effect.catchDefect((e) => Schema.is(OfficeError)(e) ? Effect.fail(e) : Effect.die(e)))

/** Remaps every indirect reference inside a `PdfValue` using `map`. */
export const remapRefs = (value: PdfValue, map: ReadonlyMap<number, number>): PdfValue => {
  if (!isPdfObject(value)) return value
  switch (value._tag) {
    case "Ref":
      return pdfRef(map.get(value.id) ?? value.id, value.gen)
    case "Array":
      return pdfArray(Arr.map(value.items, (item) => remapRefs(item, map)))
    case "Dict": {
      const entries = new Map<string, PdfValue>()
      for (const [k, v] of value.entries) entries.set(k, remapRefs(v, map))
      return { _tag: "Dict", entries }
    }
    case "Stream": {
      const dict = remapRefs(value.dict, map)
      return { _tag: "Stream", dict: isDict(dict) ? dict : value.dict, data: value.data }
    }
    default:
      return value
  }
}

/**
 * Collects all indirect object ids reachable from `startIds`, never descending
 * into `/Page` or `/Pages` dicts that are not themselves in `startIds` and
 * skipping page-tree `/Parent` links.
 */
export const collectReachable = (
  objects: ReadonlyMap<number, PdfValue>,
  startIds: ReadonlyArray<number>
): ReadonlySet<number> => {
  const startSet = new Set(startIds)
  const seen = new Set<number>()
  const isPageOrPages = (value: PdfValue | undefined): boolean => {
    if (!isDict(value)) return false
    const typeVal = value.entries.get("Type")
    return isName(typeVal) && (typeVal.value === "Page" || typeVal.value === "Pages")
  }
  const worklist: Array<PdfValue | undefined> = []
  for (const id of startIds) {
    if (!seen.has(id)) {
      seen.add(id)
      worklist.push(objects.get(id))
    }
  }
  while (worklist.length > 0) {
    const value = worklist.pop()
    if (!isPdfObject(value)) continue
    switch (value._tag) {
      case "Ref":
        if (!seen.has(value.id)) {
          const target = objects.get(value.id)
          if (!startSet.has(value.id) && isPageOrPages(target)) break
          seen.add(value.id)
          worklist.push(target)
        }
        break
      case "Array":
        for (const item of value.items) worklist.push(item)
        break
      case "Dict": {
        const isPageTree = isPageOrPages(value)
        for (const [key, item] of value.entries) {
          if (key === "Parent" && isPageTree) continue
          worklist.push(item)
        }
        break
      }
      case "Stream":
        worklist.push(value.dict)
        break
    }
  }
  return seen
}

// -- Compression & PNG decoding for PDF Image XObjects ----------------------

const pipeStream = (
  bytes: Uint8Array,
  transform: CompressionStream | DecompressionStream
): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.tryPromise({
    try: () =>
      new Response(new Blob([new Uint8Array(bytes)]).stream().pipeThrough(transform))
        .arrayBuffer()
        .then((buf) => new Uint8Array(buf)),
    catch: (cause) => unsupported(`Stream compression failed: ${String(cause)}`)
  })

export const deflateZlib = (bytes: Uint8Array): Effect.Effect<Uint8Array, OfficeError> =>
  pipeStream(bytes, new CompressionStream("deflate"))

export const inflateZlib = (bytes: Uint8Array): Effect.Effect<Uint8Array, OfficeError> =>
  pipeStream(bytes, new DecompressionStream("deflate"))

export interface DecodedPng {
  readonly width: number
  readonly height: number
  readonly rgb: Uint8Array
  readonly alpha?: Uint8Array | undefined
}

const paeth = (a: number, b: number, c: number): number => {
  const p = a + b - c
  const pa = Math.abs(p - a)
  const pb = Math.abs(p - b)
  const pc = Math.abs(p - c)
  return pa <= pb && pa <= pc ? a : pb <= pc ? b : c
}

/** The start and step of each pass of an interlaced PNG: x, y, x step, y step. */
const interlacePasses = [
  [0, 0, 8, 8],
  [4, 0, 8, 8],
  [0, 4, 4, 8],
  [2, 0, 4, 4],
  [0, 2, 2, 4],
  [1, 0, 2, 2],
  [0, 1, 1, 2]
] as const

/** Channels and allowed bit depths of each PNG colour type. */
const pngColorTypes: {
  readonly [type: number]: { readonly channels: number; readonly depths: ReadonlyArray<number> }
} = {
  0: { channels: 1, depths: [1, 2, 4, 8, 16] },
  2: { channels: 3, depths: [8, 16] },
  3: { channels: 1, depths: [1, 2, 4, 8] },
  4: { channels: 2, depths: [8, 16] },
  6: { channels: 4, depths: [8, 16] }
}

/**
 * Decodes a PNG into 8-bit RGB and an optional alpha plane. Every colour type, bit depth
 * and interlacing is read, and 16-bit samples are reduced to 8.
 */
export const decodePngForPdf = (bytes: Uint8Array): Effect.Effect<DecodedPng, OfficeError> =>
  Effect.gen(function*() {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    let offset = 8
    let [width, height, depth, colorType, interlace] = [0, 0, 0, 0, 0]
    let palette: Uint8Array = new Uint8Array()
    let transparency: Uint8Array | undefined
    const idat: Array<Uint8Array> = []

    while (offset + 8 <= bytes.length) {
      const length = view.getUint32(offset)
      const type = String.fromCharCode(...bytes.subarray(offset + 4, offset + 8))
      const dataStart = offset + 8
      const dataEnd = dataStart + length
      if (dataEnd > bytes.length || type === "IEND") break
      if (type === "IHDR") {
        width = view.getUint32(dataStart)
        height = view.getUint32(dataStart + 4)
        depth = bytes[dataStart + 8]!
        colorType = bytes[dataStart + 9]!
        interlace = bytes[dataStart + 12]!
      } else if (type === "PLTE") palette = bytes.subarray(dataStart, dataEnd)
      else if (type === "tRNS") transparency = bytes.subarray(dataStart, dataEnd)
      else if (type === "IDAT") idat.push(bytes.subarray(dataStart, dataEnd))
      offset = dataEnd + 4
    }

    const layout = pngColorTypes[colorType]
    if (
      layout === undefined || !layout.depths.includes(depth) || interlace > 1 || (colorType === 3 && palette.length < 3)
    ) {
      return yield* unsupported(
        `Invalid PNG format (bitDepth=${depth}, colorType=${colorType}, interlace=${interlace})`
      )
    }
    const { channels } = layout
    const raw = yield* inflateZlib(Bytes.concat(idat))
    const pixelBits = channels * depth
    const passes: ReadonlyArray<readonly [number, number, number, number]> = interlace === 1
      ? interlacePasses
      : [[0, 0, 1, 1]]

    const rgb = new Uint8Array(width * height * 3)
    const hasAlpha = colorType === 4 || colorType === 6 || transparency !== undefined
    const alpha = hasAlpha ? new Uint8Array(width * height).fill(255) : undefined
    const max = 2 ** depth - 1
    // The one colour that is see-through, in full samples, for images without a palette
    const clear = transparency === undefined || colorType === 3
      ? undefined
      : Arr.makeBy(channels, (i) => ((transparency![i * 2] ?? 0) << 8) | (transparency![i * 2 + 1] ?? 0))

    let start = 0
    for (const [x0, y0, stepX, stepY] of passes) {
      const columns = Math.ceil((width - x0) / stepX)
      const rows = Math.ceil((height - y0) / stepY)
      if (columns <= 0 || rows <= 0) continue
      const rowBytes = Math.ceil((columns * pixelBits) / 8)
      const size = rows * (rowBytes + 1)
      if (start + size > raw.length) return yield* unsupported("The PNG image ends before its last row")
      const data = unfilterPngRows(raw.subarray(start, start + size), rowBytes, Math.max(1, pixelBits >> 3))
      start += size
      const sample = (row: number, index: number): number => {
        const at = row * rowBytes
        if (depth === 8) return data[at + index]!
        if (depth === 16) return (data[at + index * 2]! << 8) | data[at + index * 2 + 1]!
        const bit = index * depth
        return (data[at + (bit >> 3)]! >> (8 - depth - (bit & 7))) & max
      }
      const eightBit = (value: number): number =>
        depth === 8 ? value : depth === 16 ? value >> 8 : Math.round((value * 255) / max)
      for (let row = 0; row < rows; row++) {
        for (let column = 0; column < columns; column++) {
          const to = (y0 + row * stepY) * width + x0 + column * stepX
          const first = column * channels
          const a = sample(row, first)
          if (colorType === 3) {
            rgb[to * 3] = palette[a * 3] ?? 0
            rgb[to * 3 + 1] = palette[a * 3 + 1] ?? 0
            rgb[to * 3 + 2] = palette[a * 3 + 2] ?? 0
            if (alpha !== undefined) alpha[to] = transparency?.[a] ?? 255
            continue
          }
          const color = colorType === 2 || colorType === 6
          const b = color ? sample(row, first + 1) : a
          const c = color ? sample(row, first + 2) : a
          rgb[to * 3] = eightBit(a)
          rgb[to * 3 + 1] = eightBit(b)
          rgb[to * 3 + 2] = eightBit(c)
          if (alpha === undefined) continue
          if (clear !== undefined) {
            if (a === clear[0] && (!color || (b === clear[1] && c === clear[2]))) alpha[to] = 0
          } else alpha[to] = eightBit(sample(row, first + channels - 1))
        }
      }
    }
    return { width, height, rgb, ...(alpha === undefined ? {} : { alpha }) }
  })
