import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Eml from "../src/Eml.ts"

it.effect("creates, edits, attaches files, and preserves unknown headers", () =>
  Effect.gen(function*() {
    const attachmentBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3])
    const draft = Eml.make({
      from: { name: "Effect Bot", email: "bot@effect.website" },
      to: ["ada@example.com", { name: "Grace Hopper", email: "grace@example.com" }],
      subject: "Hello {{name}} — Café",
      date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
      text: "Hi {{name}}",
      html: "<p>Hi <b>{{name}}</b></p>",
      headers: [{ name: "X-Trace-Id", value: "trace-42" }]
    })

    const saved = yield* draft.pipe(
      Eml.replaceText("{{name}}", "Ada"),
      Eml.attach({ filename: "report.docx", contentType: "application/octet-stream", bytes: attachmentBytes }),
      Eml.encode
    )
    const reopened = yield* Eml.decode(saved)
    assert.strictEqual(Eml.subject(reopened), "Hello Ada — Café")
    assert.strictEqual(Eml.text(reopened), "Hi Ada")
    assert.strictEqual(Eml.html(reopened), "<p>Hi <b>Ada</b></p>")
    assert.strictEqual(Eml.header(reopened, "x-trace-id"), "trace-42")
    assert.deepStrictEqual(Eml.date(reopened), DateTime.makeUnsafe("2026-05-01T17:00:00Z"))
    const files = Eml.attachments(reopened)
    assert.deepStrictEqual(Arr.map(files, (f) => f.filename), ["report.docx"])
    assert.deepStrictEqual(files[0]?.bytes, attachmentBytes)
  }))
