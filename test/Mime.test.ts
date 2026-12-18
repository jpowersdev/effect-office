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
