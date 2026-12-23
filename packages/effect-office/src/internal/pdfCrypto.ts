/**
 * Pure-TypeScript PDF Standard Security Handler decryption
 * (V1/V2 RC4-40/128, V4 AES-128-CBC, V5 R5/R6 AES-256-CBC).
 * Zero runtime dependencies: pure MD5 + RC4 + Web Crypto SHA-256/384/512 & AES-CBC.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { utf8Encode } from "./text.ts"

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

const MD5_K = Arr.makeBy(64, (i) => Math.floor(Math.abs(Math.sin(i + 1)) * 0x100000000) >>> 0)

const md5 = (input: Uint8Array): Uint8Array => {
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
  const raw = utf8Encode(password)
  const take = Math.min(32, raw.length)
  out.set(raw.subarray(0, take), 0)
  if (take < 32) out.set(PAD.subarray(0, 32 - take), take)
  return out
}

export type PdfCipherMode = "none" | "rc4" | "aes128" | "aes256"

export interface PdfEncryptionInfo {
  readonly v: number
  readonly r: number
  readonly keyLengthBytes: number
  readonly o: Uint8Array
  readonly u: Uint8Array
  readonly oe?: Uint8Array | undefined
  readonly ue?: Uint8Array | undefined
  readonly perms?: Uint8Array | undefined
  readonly p: number
  readonly fileId: Uint8Array
  readonly encryptMetadata: boolean
  readonly stmMode: PdfCipherMode
  readonly strMode: PdfCipherMode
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
  let digest = md5(Bytes.concat(parts))
  if (info.r >= 3) {
    for (let i = 0; i < 50; i++) {
      digest = md5(digest.subarray(0, info.keyLengthBytes))
    }
  }
  return digest.subarray(0, info.keyLengthBytes)
}

export const verifyUserPassword = (info: PdfEncryptionInfo, key: Uint8Array): boolean => {
  const expected = computeUserEntry(info, key)
  const checkLen = info.r === 2 ? 32 : 16
  return Bytes.Equivalence(expected.subarray(0, checkLen), info.u.subarray(0, checkLen))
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

const zeroIv = new Uint8Array(16)

const cryptoFail = (cause: unknown): OfficeError =>
  OfficeError.make({
    reason: Unsupported.make({ message: `AES-256 PDF key derivation failed: ${String(cause)}` })
  })

const shaDigest = (
  algorithm: "SHA-256" | "SHA-384" | "SHA-512",
  data: Uint8Array
): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.tryPromise({
    try: () => crypto.subtle.digest(algorithm, data as Uint8Array<ArrayBuffer>).then((buf) => new Uint8Array(buf)),
    catch: cryptoFail
  })

export const aesCbcEncryptNoPad = (
  key: Uint8Array,
  iv: Uint8Array,
  plaintext: Uint8Array
): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.tryPromise({
    try: () =>
      crypto.subtle
        .importKey("raw", key as Uint8Array<ArrayBuffer>, "AES-CBC", false, ["encrypt"])
        .then((cryptoKey) =>
          crypto.subtle.encrypt(
            { name: "AES-CBC", iv: iv as Uint8Array<ArrayBuffer> },
            cryptoKey,
            plaintext as Uint8Array<ArrayBuffer>
          )
        )
        .then((buf) => new Uint8Array(buf).subarray(0, plaintext.length)),
    catch: cryptoFail
  })

const aesCbcDecryptNoPad = (
  key: Uint8Array,
  iv: Uint8Array,
  ciphertext: Uint8Array
): Effect.Effect<Uint8Array, OfficeError> => {
  if (ciphertext.length === 0) return Effect.succeed(new Uint8Array(0))
  const lastBlock = ciphertext.subarray(ciphertext.length - 16)
  return Effect.tryPromise({
    try: () =>
      crypto.subtle
        .importKey("raw", key as Uint8Array<ArrayBuffer>, "AES-CBC", false, ["encrypt", "decrypt"])
        .then((cryptoKey) =>
          // Synthesize a valid PKCS#7 padding block chained off `lastBlock` so Web Crypto strips it cleanly
          crypto.subtle
            .encrypt(
              { name: "AES-CBC", iv: lastBlock as Uint8Array<ArrayBuffer> },
              cryptoKey,
              new Uint8Array(0)
            )
            .then((padBuf) => {
              const combined = Bytes.concat([ciphertext, new Uint8Array(padBuf)])
              return crypto.subtle.decrypt(
                { name: "AES-CBC", iv: iv as Uint8Array<ArrayBuffer> },
                cryptoKey,
                combined as Uint8Array<ArrayBuffer>
              )
            })
        )
        .then((plain) => new Uint8Array(plain)),
    catch: cryptoFail
  })
}

/** ISO 32000-2 §7.6.4.3.4 Algorithm 2.B (hardened SHA-256/384/512 + AES-128-CBC loop for R=6). */
export const computeR6Hash = (
  passwordBytes: Uint8Array,
  salt8: Uint8Array,
  u48?: Uint8Array
): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    let k = yield* shaDigest(
      "SHA-256",
      Bytes.concat(u48 === undefined ? [passwordBytes, salt8] : [passwordBytes, salt8, u48])
    )
    for (let round = 1;; round++) {
      const unit = Bytes.concat(u48 === undefined ? [passwordBytes, k] : [passwordBytes, k, u48])
      const k1 = new Uint8Array(unit.length * 64)
      for (let i = 0; i < 64; i++) k1.set(unit, i * unit.length)
      const e = yield* aesCbcEncryptNoPad(k.subarray(0, 16), k.subarray(16, 32), k1)
      let mod3 = 0
      for (let i = 0; i < 16; i++) mod3 = (mod3 + e[i]!) % 3
      const alg = mod3 === 0 ? "SHA-256" : mod3 === 1 ? "SHA-384" : "SHA-512"
      k = yield* shaDigest(alg, e)
      if (round >= 64 && e[e.length - 1]! <= round - 32) break
    }
    return k.subarray(0, 32)
  })

const computeV5Hash = (
  r: number,
  passwordBytes: Uint8Array,
  salt8: Uint8Array,
  u48?: Uint8Array
): Effect.Effect<Uint8Array, OfficeError> =>
  r >= 6
    ? computeR6Hash(passwordBytes, salt8, u48)
    : shaDigest("SHA-256", Bytes.concat(u48 === undefined ? [passwordBytes, salt8] : [passwordBytes, salt8, u48]))

const saslMappedToNothing = new Set<number>([
  0x00ad,
  0x034f,
  0x1806,
  0x180b,
  0x180c,
  0x180d,
  0x200b,
  0x200c,
  0x200d,
  0x2060,
  0xfe00,
  0xfe01,
  0xfe02,
  0xfe03,
  0xfe04,
  0xfe05,
  0xfe06,
  0xfe07,
  0xfe08,
  0xfe09,
  0xfe0a,
  0xfe0b,
  0xfe0c,
  0xfe0d,
  0xfe0e,
  0xfe0f,
  0xfeff
])

const saslNonAsciiSpaces = new Set<number>([
  0x00a0,
  0x1680,
  0x2000,
  0x2001,
  0x2002,
  0x2003,
  0x2004,
  0x2005,
  0x2006,
  0x2007,
  0x2008,
  0x2009,
  0x200a,
  0x202f,
  0x205f,
  0x3000
])

/**
 * RFC 4013 SASLprep mapping (Table B.1 mapped-to-nothing, Table C.1.2 non-ASCII
 * spaces to U+0020, and Unicode NFKC normalization) used by ISO 32000-2 R=6.
 */
const saslPrep = (input: string): string => {
  let mapped = ""
  for (const ch of input) {
    const cp = Option.getOrElse(Str.codePointAt(0)(ch), () => 0)
    if (saslMappedToNothing.has(cp)) continue
    mapped += saslNonAsciiSpaces.has(cp) ? " " : ch
  }
  return Str.normalize("NFKC")(mapped)
}

const tryV5PasswordBytes = (
  info: PdfEncryptionInfo,
  pwBytes: Uint8Array
): Effect.Effect<Uint8Array | undefined, OfficeError> =>
  Effect.gen(function*() {
    let fileKey: Uint8Array | undefined = undefined

    // 1. Try user password (Algorithm 2.A step 1 / R=5)
    if (info.ue !== undefined && info.ue.length === 32) {
      const userValHash = yield* computeV5Hash(info.r, pwBytes, info.u.subarray(32, 40))
      if (Bytes.Equivalence(userValHash, info.u.subarray(0, 32))) {
        const userKeyEncKey = yield* computeV5Hash(info.r, pwBytes, info.u.subarray(40, 48))
        fileKey = yield* aesCbcDecryptNoPad(userKeyEncKey, zeroIv, info.ue)
      }
    }

    // 2. Fall back to owner password
    if (fileKey === undefined && info.oe !== undefined && info.oe.length === 32) {
      const u48 = info.u.subarray(0, 48)
      const ownerValHash = yield* computeV5Hash(info.r, pwBytes, info.o.subarray(32, 40), u48)
      if (Bytes.Equivalence(ownerValHash, info.o.subarray(0, 32))) {
        const ownerKeyEncKey = yield* computeV5Hash(info.r, pwBytes, info.o.subarray(40, 48), u48)
        fileKey = yield* aesCbcDecryptNoPad(ownerKeyEncKey, zeroIv, info.oe)
      }
    }

    return fileKey
  })

/**
 * Resolves the file encryption key for V5 (R=5 or R=6, AES-256) using either the
 * user password or owner password, and validates `/Perms` when present (required
 * for R=6). Returns `undefined` when the password does not match.
 */
export const resolveV5FileKey = (
  info: PdfEncryptionInfo,
  password: string
): Effect.Effect<Uint8Array | undefined, OfficeError> =>
  Effect.gen(function*() {
    if (info.u.length < 48 || info.o.length < 48) return undefined
    if (info.r >= 6 && (info.perms === undefined || info.perms.length !== 16)) return undefined

    const saslBytes = utf8Encode(saslPrep(password)).subarray(0, 127)
    const rawBytes = utf8Encode(password).subarray(0, 127)
    const primary = info.r >= 6 ? saslBytes : rawBytes
    const secondary = info.r >= 6 ? rawBytes : saslBytes

    let fileKey = yield* tryV5PasswordBytes(info, primary)
    if (fileKey === undefined && !Bytes.Equivalence(primary, secondary)) {
      fileKey = yield* tryV5PasswordBytes(info, secondary)
    }

    if (fileKey === undefined) return undefined

    // 3. Verify /Perms when present (ISO 32000-2 §7.6.4.3.3 Algorithm 2.A step 3)
    if (info.perms !== undefined) {
      if (info.perms.length !== 16) return undefined
      const permsPlain = yield* aesCbcDecryptNoPad(fileKey, zeroIv, info.perms)
      if (permsPlain[9] !== 0x61 || permsPlain[10] !== 0x64 || permsPlain[11] !== 0x62) return undefined
      const permsP = new DataView(permsPlain.buffer, permsPlain.byteOffset, 4).getInt32(0, true)
      if (permsP !== (info.p | 0)) return undefined
      const expectedMetaByte = info.encryptMetadata ? 0x54 : 0x46 // 'T' or 'F'
      if (permsPlain[8] !== expectedMetaByte) return undefined
    }

    return fileKey
  })

export const decryptBytes = (
  fileKey: Uint8Array,
  objNum: number,
  genNum: number,
  data: Uint8Array,
  mode: PdfCipherMode
): Effect.Effect<Uint8Array, OfficeError> => {
  if (mode === "none" || data.length === 0) return Effect.succeed(data)
  if (mode === "rc4") {
    const objKey = computeObjectKey(fileKey, objNum, genNum, false)
    return Effect.succeed(rc4(objKey, data))
  }
  const aesKey = mode === "aes256" ? fileKey : computeObjectKey(fileKey, objNum, genNum, true)
  if (data.length < 16) {
    return Effect.fail(OfficeError.make({ reason: Unsupported.make({ message: "Truncated AES-encrypted PDF data" }) }))
  }
  const iv = data.slice(0, 16)
  // Some files have a few bytes too many
  const ciphertext = data.slice(16, data.length - data.length % 16)
  if (ciphertext.length === 0) return Effect.succeed(new Uint8Array(0))
  return Effect.tryPromise({
    try: () =>
      crypto.subtle
        .importKey("raw", aesKey as Uint8Array<ArrayBuffer>, "AES-CBC", false, ["decrypt"])
        .then((cryptoKey) =>
          crypto.subtle.decrypt(
            { name: "AES-CBC", iv: iv as Uint8Array<ArrayBuffer> },
            cryptoKey,
            ciphertext as Uint8Array<ArrayBuffer>
          )
        )
        .then((plain) => new Uint8Array(plain)),
    catch: cryptoFail
  }).pipe(
    // Data whose padding is wrong is still good, as other readers find
    Effect.catch(() => aesCbcDecryptNoPad(aesKey, iv, ciphertext))
  )
}

export const computeUserEntry = (info: Omit<PdfEncryptionInfo, "u">, key: Uint8Array): Uint8Array => {
  if (info.r === 2) return rc4(key, PAD)
  let enc = rc4(key, md5(Bytes.concat([PAD, info.fileId])))
  for (let i = 1; i <= 19; i++) {
    const derived = new Uint8Array(key.length)
    for (let k = 0; k < key.length; k++) derived[k] = key[k]! ^ i
    enc = rc4(derived, enc)
  }
  const out = new Uint8Array(32)
  out.set(enc, 0)
  return out
}
