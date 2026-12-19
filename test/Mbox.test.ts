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

it.effect("supports mboxcl2 Content-Length framing and byte-offset random-access indexing", () =>
  Effect.gen(function*() {
    const m1 = Eml.make({
      from: "a@example.com",
      to: "b@example.com",
      subject: "One",
      date: DateTime.makeUnsafe("2026-05-01T10:00:00Z"),
      text: "Line 1\nFrom someone inside body\nLine 3"
    })
    const m2 = Eml.make({
      from: "c@example.com",
      to: "b@example.com",
      subject: "Two",
      date: DateTime.makeUnsafe("2026-05-02T10:00:00Z"),
      text: "Second body"
    })
    const cl2Bytes = yield* Mbox.encode([m1, m2], { mode: "mboxcl2" })
    const cl2Text = new TextDecoder().decode(cl2Bytes)
    assert.include(cl2Text, "Content-Length:")
    assert.notInclude(cl2Text, ">From someone")

    const entries = yield* Stream.runCollect(Mbox.decode(cl2Bytes, { mode: "mboxcl2" }))
    assert.strictEqual(entries.length, 2)
    assert.include(Eml.text(entries[0]!.email) ?? "", "From someone inside body")
    assert.strictEqual(Eml.subject(entries[1]!.email), "Two")

    // Random-access index seek directly to the 2nd message
    const idx = Mbox.index(cl2Bytes, { mode: "mboxcl2" })
    assert.strictEqual(idx.length, 2)
    assert.strictEqual(idx[1]?.envelopeFrom, "c@example.com")
    const secondSlice = cl2Bytes.subarray(idx[1]!.offset, idx[1]!.offset + idx[1]!.length)
    const sought = yield* Stream.runCollect(Mbox.decode(secondSlice, { mode: "mboxcl2" }))
    assert.strictEqual(sought.length, 1)
    assert.strictEqual(Eml.subject(sought[0]!.email), "Two")

    // Streaming decodeChannel with mboxcl2 across small chunks respects Content-Length
    const tinyChunks: Array<Uint8Array> = []
    for (let i = 0; i < cl2Bytes.length; i += 19) {
      tinyChunks.push(cl2Bytes.subarray(i, Math.min(cl2Bytes.length, i + 19)))
    }
    const streamedCl2 = yield* Stream.fromIterable(tinyChunks).pipe(
      Stream.pipeThroughChannel(Mbox.decodeChannel({ mode: "mboxcl2" })),
      Stream.runCollect
    )
    assert.strictEqual(streamedCl2.length, 2)
    assert.include(Eml.text(streamedCl2[0]!.email) ?? "", "From someone inside body")
    assert.strictEqual(Eml.subject(streamedCl2[1]!.email), "Two")

    // CRLF mboxcl2 framing matches exact raw bytes in index, decode, and decodeStream
    const crlfRaw = new TextEncoder().encode(
      [
        "From a@example.com Fri May  1 10:00:00 2026",
        "From: a@example.com",
        "To: b@example.com",
        "Subject: First",
        "Content-Length: 9",
        "",
        "a",
        "b",
        "c",
        "From c@example.com Fri May  2 10:00:00 2026",
        "From: c@example.com",
        "To: b@example.com",
        "Subject: Second",
        "Content-Length: 9",
        "",
        "x",
        "y",
        "z",
        ""
      ].join("\r\n")
    )
    assert.strictEqual(Mbox.index(crlfRaw, { mode: "mboxcl2" }).length, 2)
    const crlfBuffered = yield* Stream.runCollect(Mbox.decode(crlfRaw, { mode: "mboxcl2" }))
    const crlfStreamed = yield* Stream.runCollect(Mbox.decodeStream(Stream.make(crlfRaw), { mode: "mboxcl2" }))
    assert.strictEqual(crlfBuffered.length, 2)
    assert.strictEqual(crlfStreamed.length, 2)
    assert.strictEqual(Eml.subject(crlfStreamed[1]!.email), "Second")

    // Re-encoding an edited email with a stale Content-Length header recomputes Content-Length
    const staleEmail = Eml.setHeader(m1, "Content-Length", "999999")
    const reencoded = yield* Mbox.encode([staleEmail, m2], { mode: "mboxcl2" })
    const redecoded = yield* Stream.runCollect(Mbox.decode(reencoded, { mode: "mboxcl2" }))
    assert.strictEqual(redecoded.length, 2)

    // Raw 8-bit ISO-8859-1 bodies and empty intermediate stream chunks survive decode and decodeStream
    const hdr = new TextEncoder().encode(
      "From a@example.com Fri May  1 10:00:00 2026\nFrom: a@example.com\nSubject: Café\nContent-Type: text/plain; charset=iso-8859-1\nContent-Transfer-Encoding: 8bit\n\n"
    )
    const body = new Uint8Array([0x63, 0x61, 0x66, 0xe9, 0x0a]) // "café\n" in ISO-8859-1
    const raw8 = new Uint8Array(hdr.length + body.length)
    raw8.set(hdr, 0)
    raw8.set(body, hdr.length)
    const decoded8 = yield* Stream.runCollect(Mbox.decode(raw8))
    assert.strictEqual(Eml.subject(decoded8[0]!.email), "Café")
    assert.strictEqual(Eml.text(decoded8[0]!.email), "café")

    const splitWithEmpty = Stream.make(raw8.subarray(0, 50), new Uint8Array(0), raw8.subarray(50))
    const streamed8 = yield* splitWithEmpty.pipe(Mbox.decodeStream, Stream.runCollect)
    assert.strictEqual(streamed8.length, 1)
    assert.strictEqual(Eml.text(streamed8[0]!.email), "café")

    // Re-encoding 8-bit ISO-8859-1 messages through Mbox.encode and Mbox.encodeStream preserves bytes losslessly
    const reencoded8 = yield* Mbox.encode(decoded8)
    const roundTripped8 = yield* Stream.runCollect(Mbox.decode(reencoded8))
    assert.strictEqual(Eml.text(roundTripped8[0]!.email), "café")

    const reencodedStream8 = yield* Stream.fromIterable(decoded8).pipe(
      Mbox.encodeStream,
      Mbox.decodeStream,
      Stream.runCollect
    )
    assert.strictEqual(Eml.text(reencodedStream8[0]!.email), "café")

    // mboxcl2 preserves explicit trailing blank lines inside Content-Length across buffered and streaming decode
    const trailingMsg = Eml.make({
      from: "a@example.com",
      to: "b@example.com",
      subject: "Trailing",
      text: "hello\r\n\r\n"
    })
    const cl2TrailBytes = yield* Mbox.encode([trailingMsg, m2], { mode: "mboxcl2" })
    const cl2TrailBuf = yield* Stream.runCollect(Mbox.decode(cl2TrailBytes, { mode: "mboxcl2" }))
    const cl2TrailStream = yield* Stream.make(cl2TrailBytes.subarray(0, 40), cl2TrailBytes.subarray(40)).pipe(
      (s) => Mbox.decodeStream(s, { mode: "mboxcl2" }),
      Stream.runCollect
    )
    assert.strictEqual(Eml.text(cl2TrailBuf[0]!.email), "hello\r\n\r\n")
    assert.strictEqual(Eml.text(cl2TrailStream[0]!.email), "hello\r\n\r\n")
    assert.strictEqual(Eml.text(cl2TrailBuf[1]!.email), "Second body")
    assert.strictEqual(Eml.text(cl2TrailStream[1]!.email), "Second body")

    // mboxcl2 preserves exact binary attachment bytes (including bare LF and trailing CR) across decode and encode
    const binPayload = new Uint8Array([65, 10, 66, 13])
    const binHdr = new TextEncoder().encode(
      "From a@example.com Fri May  1 10:00:00 2026\nFrom: a@example.com\nSubject: Bin\nContent-Type: application/octet-stream; name=\"x.bin\"\nContent-Disposition: attachment; filename=\"x.bin\"\nContent-Transfer-Encoding: binary\nContent-Length: 4\n\n"
    )
    const binRaw = new Uint8Array(binHdr.length + binPayload.length + 2)
    binRaw.set(binHdr, 0)
    binRaw.set(binPayload, binHdr.length)
    binRaw[binHdr.length + binPayload.length] = 0x0a
    binRaw[binHdr.length + binPayload.length + 1] = 0x0a
    const binBuf = yield* Stream.runCollect(Mbox.decode(binRaw, { mode: "mboxcl2" }))
    const binStream = yield* Stream.make(binRaw.subarray(0, 80), binRaw.subarray(80)).pipe(
      (s) => Mbox.decodeStream(s, { mode: "mboxcl2" }),
      Stream.runCollect
    )
    assert.deepStrictEqual(Eml.attachments(binBuf[0]!.email)[0]?.bytes, binPayload)
    assert.deepStrictEqual(Eml.attachments(binStream[0]!.email)[0]?.bytes, binPayload)
    const binReencoded = yield* Mbox.encode(binBuf, { mode: "mboxcl2" })
    const binRoundTripped = yield* Stream.runCollect(Mbox.decode(binReencoded, { mode: "mboxcl2" }))
    assert.deepStrictEqual(Eml.attachments(binRoundTripped[0]!.email)[0]?.bytes, binPayload)
  }))
