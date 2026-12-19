/**
 * Pure-TypeScript PDF Standard Security Handler decryption (V1/V2 RC4-40/128, V4 AES-128-CBC).
 * Zero runtime dependencies: pure MD5 + RC4 + Web Crypto AES-CBC.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { OfficeError, Unsupported } from "../OfficeError.ts"

const PAD = new Uint8Array([
  0x28,
  0xbf,
  0x4e,
  0x5e,
  0x4e,
  0x75,
  0x8a,
  0x41,
  0x64,
  0x00,
  0x4e,
  0x56,
  0xff,
  0xfa,
  0x01,
  0x08,
  0x2e,
  0x2e,
  0x00,
  0xb6,
  0xd0,
  0x68,
  0x3e,
  0x80,
  0x2f,
  0x0c,
  0xa9,
  0xfe,
  0x64,
  0x53,
  0x69,
  0x7a
])

const MD5_S = [
  7,
  12,
  17,
  22,
  7,
  12,
  17,
  22,
  7,
  12,
  17,
  22,
  7,
  12,
  17,
  22,
  5,
  9,
  14,
  20,
  5,
  9,
  14,
  20,
  5,
  9,
  14,
  20,
  5,
  9,
  14,
  20,
  4,
  11,
  16,
  23,
  4,
  11,
  16,
  23,
  4,
  11,
  16,
  23,
  4,
  11,
  16,
  23,
  6,
  10,
  15,
  21,
  6,
  10,
  15,
  21,
  6,
  10,
  15,
  21,
  6,
  10,
  15,
  21
]

const MD5_K = Array.from({ length: 64 }, (_, i) => Math.floor(Math.abs(Math.sin(i + 1)) * 0x100000000) >>> 0)

export const md5 = (input: Uint8Array): Uint8Array => {
  const bitLen = input.length * 8
  const padLen = ((56 - ((input.length + 1) % 64)) + 64) % 64
  const msg = new Uint8Array(input.length + 1 + padLen + 8)
  msg.set(input)
  msg[input.length] = 0x80
  const dv = new DataView(msg.buffer)
  dv.setUint32(msg.length - 8, bitLen >>> 0, true)
  dv.setUint32(msg.length - 4, Math.floor(bitLen / 0x100000000) >>> 0, true)

  let a0 = 0x67452301
  let b0 = 0xefcdab89
  let c0 = 0x98badcfe
  let d0 = 0x10325476

  const M = new Uint32Array(16)
  for (let offset = 0; offset < msg.length; offset += 64) {
    for (let j = 0; j < 16; j++) M[j] = dv.getUint32(offset + j * 4, true)
    let a = a0
    let b = b0
    let c = c0
    let d = d0
    for (let i = 0; i < 64; i++) {
      let f = 0
      let g = 0
      if (i < 16) {
        f = (b & c) | (~b & d)
        g = i
      } else if (i < 32) {
        f = (d & b) | (~d & c)
        g = (5 * i + 1) % 16
      } else if (i < 48) {
        f = b ^ c ^ d
        g = (3 * i + 5) % 16
      } else {
        f = c ^ (b | ~d)
        g = (7 * i) % 16
      }
      const tmp = (a + f + MD5_K[i]! + M[g]!) >>> 0
      const s = MD5_S[i]!
      const rot = ((tmp << s) | (tmp >>> (32 - s))) >>> 0
      a = d
      d = c
      c = b
      b = (b + rot) >>> 0
    }
    a0 = (a0 + a) >>> 0
    b0 = (b0 + b) >>> 0
    c0 = (c0 + c) >>> 0
    d0 = (d0 + d) >>> 0
  }
  const out = new Uint8Array(16)
  const outView = new DataView(out.buffer)
  outView.setUint32(0, a0, true)
  outView.setUint32(4, b0, true)
  outView.setUint32(8, c0, true)
  outView.setUint32(12, d0, true)
  return out
}

export const rc4 = (key: Uint8Array, data: Uint8Array): Uint8Array => {
  const S = new Uint8Array(256)
  for (let i = 0; i < 256; i++) S[i] = i
  let j = 0
  for (let i = 0; i < 256; i++) {
    j = (j + S[i]! + key[i % key.length]!) & 0xff
    const t = S[i]!
    S[i] = S[j]!
    S[j] = t
  }
  const out = new Uint8Array(data.length)
  let i = 0
  j = 0
  for (let k = 0; k < data.length; k++) {
    i = (i + 1) & 0xff
    j = (j + S[i]!) & 0xff
    const t = S[i]!
    S[i] = S[j]!
    S[j] = t
    out[k] = data[k]! ^ S[(S[i]! + S[j]!) & 0xff]!
  }
  return out
}

const padPassword = (password: string): Uint8Array => {
  const out = new Uint8Array(32)
  const raw = new TextEncoder().encode(password)
  const take = Math.min(32, raw.length)
  out.set(raw.subarray(0, take), 0)
  if (take < 32) out.set(PAD.subarray(0, 32 - take), take)
  return out
}

export interface PdfEncryptionInfo {
  readonly v: number
  readonly r: number
  readonly keyLengthBytes: number
  readonly o: Uint8Array
  readonly u: Uint8Array
  readonly p: number
  readonly fileId: Uint8Array
  readonly encryptMetadata: boolean
  readonly aes: boolean
}

export const computeEncryptionKey = (
  info: PdfEncryptionInfo,
  password: string
): Uint8Array => {
  const padded = padPassword(password)
  const pBytes = new Uint8Array(4)
  new DataView(pBytes.buffer).setInt32(0, info.p, true)
  const parts: Array<Uint8Array> = [padded, info.o, pBytes, info.fileId]
  if (info.r >= 4 && !info.encryptMetadata) {
    parts.push(new Uint8Array([0xff, 0xff, 0xff, 0xff]))
  }
  const total = Arr.reduce(parts, 0, (n, b) => n + b.length)
  const buf = new Uint8Array(total)
  let pos = 0
  for (const part of parts) {
    buf.set(part, pos)
    pos += part.length
  }
  let digest = md5(buf)
  if (info.r >= 3) {
    for (let i = 0; i < 50; i++) {
      digest = md5(digest.subarray(0, info.keyLengthBytes))
    }
  }
  return digest.subarray(0, info.keyLengthBytes)
}

export const verifyUserPassword = (info: PdfEncryptionInfo, key: Uint8Array): boolean => {
  if (info.r === 2) {
    const expected = rc4(key, PAD)
    for (let i = 0; i < 32; i++) {
      if (expected[i] !== info.u[i]) return false
    }
    return true
  }
  const buf = new Uint8Array(32 + info.fileId.length)
  buf.set(PAD, 0)
  buf.set(info.fileId, 32)
  let enc = rc4(key, md5(buf))
  for (let i = 1; i <= 19; i++) {
    const derived = new Uint8Array(key.length)
    for (let k = 0; k < key.length; k++) derived[k] = key[k]! ^ i
    enc = rc4(derived, enc)
  }
  for (let i = 0; i < 16; i++) {
    if (enc[i] !== info.u[i]) return false
  }
  return true
}

export const computeObjectKey = (
  fileKey: Uint8Array,
  objNum: number,
  genNum: number,
  aes: boolean
): Uint8Array => {
  const extra = aes ? 9 : 5
  const buf = new Uint8Array(fileKey.length + extra)
  buf.set(fileKey, 0)
  let p = fileKey.length
  buf[p++] = objNum & 0xff
  buf[p++] = (objNum >>> 8) & 0xff
  buf[p++] = (objNum >>> 16) & 0xff
  buf[p++] = genNum & 0xff
  buf[p++] = (genNum >>> 8) & 0xff
  if (aes) {
    buf[p++] = 0x73 // 's'
    buf[p++] = 0x41 // 'A'
    buf[p++] = 0x6c // 'l'
    buf[p++] = 0x54 // 'T'
  }
  const digest = md5(buf)
  return digest.subarray(0, Math.min(16, fileKey.length + 5))
}

export const decryptBytes = (
  fileKey: Uint8Array,
  objNum: number,
  genNum: number,
  data: Uint8Array,
  aes: boolean
): Effect.Effect<Uint8Array, OfficeError> => {
  if (data.length === 0) return Effect.succeed(data)
  const objKey = computeObjectKey(fileKey, objNum, genNum, aes)
  if (!aes) return Effect.succeed(rc4(objKey, data))
  if (data.length < 16) {
    return Effect.fail(OfficeError.make({ reason: Unsupported.make({ message: "Truncated AES-encrypted PDF data" }) }))
  }
  const iv = data.slice(0, 16)
  const ciphertext = data.slice(16)
  if (ciphertext.length === 0) return Effect.succeed(new Uint8Array(0))
  return Effect.tryPromise({
    try: () =>
      crypto.subtle
        .importKey("raw", objKey as Uint8Array<ArrayBuffer>, "AES-CBC", false, ["decrypt"])
        .then((cryptoKey) =>
          crypto.subtle.decrypt(
            { name: "AES-CBC", iv: iv as Uint8Array<ArrayBuffer> },
            cryptoKey,
            ciphertext as Uint8Array<ArrayBuffer>
          )
        )
        .then((plain) => new Uint8Array(plain)),
    catch: (cause) =>
      OfficeError.make({ reason: Unsupported.make({ message: `AES PDF decryption failed: ${String(cause)}` }) })
  })
}

export const computeUserEntry = (info: Omit<PdfEncryptionInfo, "u">, key: Uint8Array): Uint8Array => {
  if (info.r === 2) return rc4(key, PAD)
  const buf = new Uint8Array(32 + info.fileId.length)
  buf.set(PAD, 0)
  buf.set(info.fileId, 32)
  let enc = rc4(key, md5(buf))
  for (let i = 1; i <= 19; i++) {
    const derived = new Uint8Array(key.length)
    for (let k = 0; k < key.length; k++) derived[k] = key[k]! ^ i
    enc = rc4(derived, enc)
  }
  const out = new Uint8Array(32)
  out.set(enc, 0)
  return out
}
