import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Stream from "effect/Stream"
import * as Eml from "../src/Eml.ts"
import * as Mbox from "../src/Mbox.ts"

it.effect("round-trips multiple emails through Mbox with mboxrd escaping and incremental streaming", () =>
  Effect.gen(function*() {
    const first = Eml.make({
      from: { name: "Ada Lovelace", email: "ada@example.com" },
      to: "events@effect.website",
      subject: "First message",
      date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
      text: "Hello!\nFrom the team:\n>From a quoted line.\nDone."
    })
    const second = Eml.make({
      from: "grace@example.com",
      to: "events@effect.website",
      subject: "Second message",
      date: DateTime.makeUnsafe("2026-05-02T09:30:00Z"),
      text: "Plain body",
      html: "<p>HTML body</p>"
    })

    const mboxText = Mbox.encodeString([first, second])
    assert.include(mboxText, "From ada@example.com Fri May  1 17:00:00 2026\n")
    assert.include(mboxText, "\n>From the team:\n")
    assert.include(mboxText, "\n>>From a quoted line.\n")

    const entries = yield* Stream.runCollect(Mbox.decodeString(mboxText))
    assert.strictEqual(entries.length, 2)
    assert.strictEqual(entries[0]?.envelopeFrom, "ada@example.com")
    assert.strictEqual(Eml.subject(entries[0]!.email), "First message")
    assert.strictEqual(Eml.text(entries[0]!.email), "Hello!\r\nFrom the team:\r\n>From a quoted line.\r\nDone.")
    assert.strictEqual(Eml.subject(entries[1]!.email), "Second message")
    assert.strictEqual(Eml.html(entries[1]!.email), "<p>HTML body</p>")

    // Incremental streaming across tiny 17-byte chunks
    const rawBytes = yield* Mbox.encode([first, second])
    const chunks: Array<Uint8Array> = []
    for (let i = 0; i < rawBytes.length; i += 17) {
      chunks.push(rawBytes.subarray(i, Math.min(rawBytes.length, i + 17)))
    }
    const streamed = yield* Stream.fromIterable(chunks).pipe(Mbox.decodeStream, Stream.runCollect)
    assert.deepStrictEqual(
      Arr.map(streamed, (e) => Eml.subject(e.email)),
      ["First message", "Second message"]
    )

    // encodeStream -> decodeStream pipeline
    const reencoded = yield* Stream.fromIterable([first, second]).pipe(
      Mbox.encodeStream,
      Mbox.decodeStream,
      Stream.runCollect
    )
    assert.strictEqual(reencoded.length, 2)

    // Channel composition via Stream.pipeThroughChannel
    const viaChannels = yield* Stream.fromIterable([first, second]).pipe(
      Stream.pipeThroughChannel(Mbox.encodeChannel()),
      Stream.pipeThroughChannel(Mbox.decodeChannel()),
      Stream.runCollect
    )
    assert.deepStrictEqual(
      Arr.map(viaChannels, (e) => Eml.subject(e.email)),
      ["First message", "Second message"]
    )
  }))
