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

it.effect("supports inline cid: assets, RFC 2231 non-ASCII filenames, threading reply, charsets, and S/MIME inspection", () =>
  Effect.gen(function*() {
    const logoBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4])
    const pdfBytes = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d])
    const original = Eml.make({
      from: { name: "Alice", email: "alice@example.com" },
      to: { name: "Bob", email: "bob@example.com" },
      subject: "Quarterly Report",
      messageId: "<msg-1@example.com>",
      text: "See logo and attached PDF.",
      html: "<p>Hello <img src=\"cid:logo@example.com\"/></p>",
      inline: [{ cid: "logo@example.com", contentType: "image/png", bytes: logoBytes, filename: "logo.png" }],
      attachments: [{ filename: "résumé — 東京.pdf", contentType: "application/pdf", bytes: pdfBytes }]
    })
    const raw = Eml.encodeString(original)
    assert.include(raw, "multipart/related")
    assert.include(raw, "filename*=UTF-8''")
    const reopened = yield* Eml.decodeString(raw)
    const assets = Eml.inlineAssets(reopened)
    assert.strictEqual(assets.length, 1)
    assert.strictEqual(assets[0]?.cid, "logo@example.com")
    assert.deepStrictEqual(assets[0]?.bytes, logoBytes)
    assert.deepStrictEqual(reopened.pipe(Eml.attachments, Arr.map((a) => a.filename)), ["résumé — 東京.pdf"])

    // Threading reply
    const followUp = Eml.reply(reopened, {
      from: "bob@example.com",
      messageId: "<msg-2@example.com>",
      text: "Thanks Alice!"
    })
    assert.strictEqual(Eml.subject(followUp), "Re: Quarterly Report")
    assert.strictEqual(Eml.inReplyTo(followUp), "<msg-1@example.com>")
    assert.deepStrictEqual(Eml.references(followUp), ["<msg-1@example.com>"])
    assert.include(Eml.to(followUp) ?? "", "alice@example.com")

    // Non-UTF-8 body charset (Windows-1252 euro sign 0x80)
    const win1252 = [
      "From: a@example.com",
      "To: b@example.com",
      "Subject: Euro",
      "Content-Type: text/plain; charset=windows-1252",
      "Content-Transfer-Encoding: quoted-printable",
      "",
      "Total: =8099"
    ].join("\r\n")
    const decodedWin = yield* Eml.decodeString(win1252)
    assert.strictEqual(Eml.text(decodedWin), "Total: €99")
    const replacedWin = yield* decodedWin.pipe(Eml.replaceText("99", "100"), Eml.encodeString, Eml.decodeString)
    assert.strictEqual(Eml.text(replacedWin), "Total: €100")

    // S/MIME detection
    const signedRaw = [
      "From: a@example.com",
      "To: b@example.com",
      "Subject: Signed",
      "Content-Type: multipart/signed; boundary=\"sig\"; protocol=\"application/pkcs7-signature\"",
      "",
      "--sig",
      "Content-Type: text/plain",
      "",
      "Authentic text",
      "--sig",
      "Content-Type: application/pkcs7-signature",
      "Content-Transfer-Encoding: base64",
      "",
      "AAAA",
      "--sig--"
    ].join("\r\n")
    const signed = yield* Eml.decodeString(signedRaw)
    assert.isTrue(Eml.isSigned(signed))
    assert.isFalse(Eml.isEncrypted(signed))

    const encryptedRaw = [
      "From: a@example.com",
      "To: b@example.com",
      "Subject: Secret",
      "Content-Type: application/pkcs7-mime; smime-type=enveloped-data",
      "Content-Transfer-Encoding: base64",
      "",
      "AAAA"
    ].join("\r\n")
    const encrypted = yield* Eml.decodeString(encryptedRaw)
    assert.isTrue(Eml.isEncrypted(encrypted))
    assert.isFalse(Eml.isSigned(encrypted))

    // Raw 8-bit ISO-8859-1 leaf body preserves exact byte 0xe9 ("café")
    const raw8BitHead = new TextEncoder().encode(
      "From: a@example.com\r\nTo: b@example.com\r\nSubject: Latin\r\nContent-Type: text/plain; charset=iso-8859-1\r\nContent-Transfer-Encoding: 8bit\r\n\r\n"
    )
    const raw8BitBody = new Uint8Array([0x63, 0x61, 0x66, 0xe9])
    const raw8BitBytes = new Uint8Array(raw8BitHead.length + raw8BitBody.length)
    raw8BitBytes.set(raw8BitHead, 0)
    raw8BitBytes.set(raw8BitBody, raw8BitHead.length)
    const decoded8Bit = yield* Eml.decode(raw8BitBytes)
    assert.strictEqual(Eml.text(decoded8Bit), "caf\u00e9")

    // Exchange-style text/plain and text/html parts with Content-ID still resolve as bodies
    const exchangeRaw = [
      "From: a@example.com",
      "To: b@example.com",
      "Subject: Exchange",
      "Content-Type: multipart/alternative; boundary=\"alt\"",
      "",
      "--alt",
      "Content-Type: text/plain; charset=utf-8",
      "Content-ID: <plain-body@ex>",
      "",
      "Plain body",
      "--alt",
      "Content-Type: text/html; charset=utf-8",
      "Content-ID: <html-body@ex>",
      "",
      "<p>HTML body</p>",
      "--alt--"
    ].join("\r\n")
    const exMail = yield* Eml.decodeString(exchangeRaw)
    assert.strictEqual(Eml.text(exMail), "Plain body")
    assert.strictEqual(Eml.html(exMail), "<p>HTML body</p>")
    assert.strictEqual(Eml.inlineAssets(exMail).length, 0)
  }))
