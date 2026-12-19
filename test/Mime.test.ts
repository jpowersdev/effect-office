import { assert, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import * as Mime from "../src/Mime.ts"

it("encodes and decodes RFC 2047 UTF-8 header words and quoted-printable text", () => {
  const original = "Quarterly Café — Résumé"
  const encoded = Mime.encodeHeaderWord(original)
  assert.isTrue(encoded.startsWith("=?UTF-8?B?"))
  assert.strictEqual(Mime.decodeHeaderWord(encoded), original)
  assert.strictEqual(Mime.decodeHeaderWord("=?UTF-8?Q?Hello_World=21?="), "Hello World!")

  const text = new TextEncoder().encode("Line with = sign and trailing space \r\nSecond line with café")
  const qp = Mime.encodeQuotedPrintable(text)
  assert.deepStrictEqual(Mime.decodeQuotedPrintable(qp), text)
})

it.effect("parses and round-trips nested multipart entities with folded headers", () =>
  Effect.gen(function*() {
    const raw = [
      "MIME-Version: 1.0",
      "Subject: Very long",
      " folded subject",
      "Content-Type: multipart/mixed; boundary=\"outer\"",
      "",
      "--outer",
      "Content-Type: text/plain; charset=\"utf-8\"",
      "Content-Transfer-Encoding: quoted-printable",
      "",
      "Hello=20world!",
      "--outer",
      "Content-Type: application/octet-stream; name=\"bin.dat\"",
      "Content-Transfer-Encoding: base64",
      "",
      "AQIDBA==",
      "--outer--",
      ""
    ].join("\r\n")

    const entity = yield* Mime.decodeString(raw)
    assert.strictEqual(entity._tag, "Multipart")
    if (entity._tag !== "Multipart") return
    assert.strictEqual(Mime.getHeader(entity.headers, "subject"), "Very long folded subject")
    assert.strictEqual(entity.parts.length, 2)
    assert.strictEqual(entity.parts[0]?._tag, "Leaf")
    if (entity.parts[0]?._tag === "Leaf") {
      assert.strictEqual(new TextDecoder().decode(entity.parts[0].body), "Hello world!")
    }
    if (entity.parts[1]?._tag === "Leaf") {
      assert.deepStrictEqual(entity.parts[1].body, new Uint8Array([1, 2, 3, 4]))
    }

    const reparsed = yield* Mime.decodeString(Mime.encodeString(entity))
    assert.strictEqual(reparsed._tag, "Multipart")
  }))

it.effect("rejects malformed MIME headers", () =>
  Effect.gen(function*() {
    const error = yield* Effect.flip(Mime.decodeString("NotAValidHeader\r\n\r\nbody"))
    assert.strictEqual(error.reason._tag, "Unsupported")
  }))

it("decodes non-UTF-8 charsets in RFC 2047 words and RFC 2231 extended & continuation parameters", () => {
  // ISO-8859-1 and Windows-1252 encoded-words
  assert.strictEqual(Mime.decodeHeaderWord("=?iso-8859-1?Q?Caf=E9?="), "Café")
  assert.strictEqual(Mime.decodeHeaderWord("=?windows-1252?Q?Cost_=8042?="), "Cost €42")
  assert.strictEqual(Mime.decodeText(new Uint8Array([0x82, 0xa0]), "shift_jis"), "あ")

  // RFC 2231 single extended param + fallback
  const disp = Mime.parseParams(
    `attachment; filename="fallback.pdf"; filename*=${Mime.encodeRfc2231("résumé — 東京.pdf")}`
  )
  assert.strictEqual(Mime.getParam(disp, "filename"), "résumé — 東京.pdf")

  // RFC 2231 multi-part continuation
  const cont = Mime.parseParams(
    "attachment; filename*0*=UTF-8''%E6%97%A5%E6%9C%AC; filename*1*=%E8%AA%9E.txt"
  )
  assert.strictEqual(Mime.getParam(cont, "filename"), "日本語.txt")
})
