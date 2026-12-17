import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Vcard from "../src/Vcard.ts"

it.effect("round-trips multiple contacts and preserves unknown properties", () =>
  Effect.gen(function*() {
    const raw = [
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Grace Hopper",
      "EMAIL;TYPE=work:grace@example.com",
      "X-COMPILER:COBOL",
      "END:VCARD",
      "BEGIN:VCARD",
      "VERSION:4.0",
      "FN:Draft",
      "END:VCARD"
    ].join("\r\n")

    const book = yield* Vcard.decodeString(raw)
    assert.deepStrictEqual(book.pipe(Vcard.contacts, Arr.map((c) => c.fullName)), ["Grace Hopper", "Draft"])

    const edited = book.pipe(
      Vcard.flatMap((node) =>
        node.fullName === "Draft"
          ? [
            Vcard.contact({
              fullName: "Ada Lovelace",
              givenName: "Ada",
              familyName: "Lovelace",
              organization: "Analytical Engine; Lab",
              emails: [{ value: "ada@example.com", type: "work" }],
              phones: ["+1-555-0199"],
              note: "Line 1\nLine 2"
            })
          ]
          : [node]
      )
    )
    const serialized = Vcard.encodeString(edited)
    assert.include(serialized, "X-COMPILER:COBOL")

    const reopened = yield* Vcard.decodeString(serialized)
    const people = Vcard.contacts(reopened)
    assert.deepStrictEqual(Arr.map(people, (c) => c.fullName), ["Grace Hopper", "Ada Lovelace"])
    assert.strictEqual(people[1]?.organization, "Analytical Engine; Lab")
    assert.strictEqual(people[1]?.note, "Line 1\nLine 2")
    assert.deepStrictEqual(people[1]?.emails, [{ value: "ada@example.com", type: "work" }])
  }))

it.effect("rejects non-vcard input", () =>
  Effect.gen(function*() {
    const error = yield* Effect.flip(Vcard.decodeString("BEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n"))
    assert.strictEqual(error.reason._tag, "Unsupported")
  }))
