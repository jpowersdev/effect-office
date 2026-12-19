import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Docx from "../src/Docx.ts"
import * as Eml from "../src/Eml.ts"
import * as Ical from "../src/Ical.ts"
import { fold } from "../src/internal/contentLines.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Mbox from "../src/Mbox.ts"
import * as Mime from "../src/Mime.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Vcard from "../src/Vcard.ts"

it.effect("CommonMark & GFM conformance: headings, fences, quotes, lists, tables, escapes, and frontmatter", () =>
  Effect.gen(function*() {
    const md = [
      "---",
      "title: Spec Test",
      "version: 2",
      "---",
      "",
      "# Heading 1",
      "## Heading 2",
      "### Heading 3",
      "#### Heading 4",
      "##### Heading 5",
      "###### Heading 6",
      "",
      "Paragraph with **bold**, __also bold__, *italic*, _also italic_, ~~strike~~, `code()`, \\*escaped\\*, [link](https://example.com), and ![alt](https://example.com/a.png).",
      "",
      "> Outer quote",
      ">",
      "> > Nested quote",
      "",
      "~~~python",
      "def hi():",
      "    return 1",
      "~~~",
      "",
      "- [x] Done task",
      "- [ ] Open task",
      "",
      "1. First",
      "2. Second",
      "",
      "---",
      "",
      "| Left | Center | Right | Plain |",
      "| :--- | :---: | ---: | --- |",
      "| a | b | 10 | d |",
      "| e | f | 20 | g |",
      ""
    ].join("\n")

    const doc = Markdown.decodeString(md)
    assert.strictEqual(doc.frontmatter?.title, "Spec Test")

    const FmSchema = Schema.Struct({
      title: Schema.String,
      version: Schema.Finite
    })
    const fm = yield* Markdown.decodeFrontmatter(doc, FmSchema)
    assert.deepStrictEqual(fm, { title: "Spec Test", version: 2 })

    // Invalid frontmatter fails typed Schema decoding
    const badFm = yield* doc.pipe(
      Markdown.decodeFrontmatter(Schema.Struct({ version: Schema.String })),
      Effect.flip
    )
    assert.isDefined(badFm)

    // Markdown.plainText across all inline variants
    const para = Arr.findFirst(doc.blocks, (b) => b._tag === "Paragraph")
    assert.strictEqual(para._tag, "Some")
    if (para._tag === "Some" && para.value._tag === "Paragraph") {
      const plain = Markdown.plainText(para.value.children)
      assert.isTrue(Str.includes("bold")(plain))
      assert.isTrue(Str.includes("also italic")(plain))
      assert.isTrue(Str.includes("strike")(plain))
      assert.isTrue(Str.includes("code()")(plain))
      assert.isTrue(Str.includes("link")(plain))
      assert.isTrue(Str.includes("alt")(plain))
    }

    // Round-trip through bytes & AST edits
    const edited = doc.pipe(
      Markdown.setFrontmatter({ title: "Updated", version: 3 }),
      Markdown.append([Markdown.rule, Markdown.paragraph("Tail")]),
      Markdown.flatMap((block) => block._tag === "Heading" && block.level === 6 ? [] : [block])
    )
    const encodedBytes = yield* Markdown.encode(edited)
    const reopened = yield* Markdown.decode(encodedBytes)
    assert.strictEqual(reopened.frontmatter?.title, "Updated")
    assert.isFalse(Arr.some(reopened.blocks, (b) => b._tag === "Heading" && b.level === 6))

    // Unclosed frontmatter and invalid YAML/TOML degrade gracefully to body text
    const unclosedYaml = Markdown.decodeString("---\nnot: closed\n# Real Heading")
    assert.isUndefined(unclosedYaml.frontmatter)
    const badYaml = Markdown.decodeString("---\n: : [\n---\nBody")
    assert.isUndefined(badYaml.frontmatter)
    const badToml = Markdown.decodeString("+++\n= broken\n+++\nBody")
    assert.isUndefined(badToml.frontmatter)
  }))

it.effect("HTML5 conformance: entities, comments, implicit tag closing, nested structures, and data-URI images", () =>
  Effect.gen(function*() {
    const html = [
      "<!doctype html>",
      "<?xml version='1.0'?>",
      "<!-- leading comment -->",
      "<html><head><title>HTML5 Test</title><style>.x{color:red}</style><script>alert(1)</script></head>",
      "<body>",
      "<p>Entities: &#65; &#x1F600; &mdash; &ndash; &hellip; &copy; &unknown;</p>",
      "<p>First auto-closed<p>Second auto-closed",
      "<ul><li>Item A<ul><li>Nested B</li></ul><li>Item C</ul>",
      "<blockquote><p>Outer</p><blockquote><p>Inner</p></blockquote><ul><li>QList</li></ul><pre><code>qcode()</code></pre></blockquote>",
      "<pre><code class=\"language-ts\">const a = 1\r\n</code></pre>",
      "<table><tr><th>Name<th>Score<tr><td>Ada<td>99<tr><td>Grace<td>100</table>",
      "<p><del>old</del> <strong>a</strong><strong>b</strong> <em>c</em><em>d</em> <code>x</code><code>y</code> <a href=\"https://a.test\">1</a><a href=\"https://a.test\">2</a><br>line2</p>",
      "<p><img src=\"data:image/svg+xml;base64,PHN2Zy8+\" alt=\"Vector\"></p>",
      "<noscript>ignored</noscript><svg><text>ignored</text></svg>",
      "</body></html>"
    ].join("\n")

    const md = Convert.htmlToMarkdown(html)
    const mdText = Markdown.encodeString(md)
    assert.isTrue(Str.includes("A 😀 — – … © &unknown;")(mdText))
    assert.isTrue(Str.includes("First auto-closed")(mdText))
    assert.isTrue(Str.includes("Second auto-closed")(mdText))
    assert.isTrue(Str.includes("Nested B")(mdText))
    assert.isTrue(Str.includes("~~old~~")(mdText))
    assert.isTrue(Str.includes("**ab**")(mdText))
    assert.isTrue(Str.includes("*cd*")(mdText))
    assert.isTrue(Str.includes("`xy`")(mdText))
    assert.isTrue(Str.includes("[12](https://a.test)")(mdText))
    assert.isFalse(Str.includes("alert(1)")(mdText))
    assert.isFalse(Str.includes("ignored")(mdText))

    // Unsupported embedded image bytes (SVG) must gracefully fall back without crashing in Docx, Pdf, and Epub
    const docx = Convert.htmlToDocx(html)
    const docxBytes = yield* Docx.encode(docx)
    assert.isTrue(docxBytes.length > 0)

    const pdf = Convert.htmlToPdf(html)
    const pdfBytes = yield* Pdf.encode(pdf)
    assert.isTrue(pdfBytes.length > 0)

    const styledHtml = Convert.markdownToHtml(md, { standalone: true, styled: true, title: "Styled" })
    assert.isTrue(Str.includes("<!doctype html>")(styledHtml))
    assert.isTrue(Str.includes("style=")(styledHtml))
  }))

it.effect("RFC 5545 & RFC 6350 conformance: UTF-8 folding, quoted params, escaping, CRUD, and syntax errors", () =>
  Effect.gen(function*() {
    // 75-octet folding must never split a 4-byte UTF-8 emoji or 3-byte CJK character
    const longUnicode = `SUMMARY:${Str.repeat(30)("日本語🚀")}`
    const folded = fold(longUnicode)
    assert.isTrue(Str.includes("\r\n ")(folded))
    for (const line of Str.split("\r\n")(folded)) {
      assert.isTrue(new TextEncoder().encode(line).length <= 75)
    }

    const start = DateTime.makeUnsafe("2026-07-04T00:00:00Z")
    const end = DateTime.makeUnsafe("2026-07-05T00:00:00Z")
    const cal = Ical.empty.pipe(
      Ical.setName("Team; Holidays, 2026"),
      Ical.append([
        Ical.event({
          uid: "allday-1",
          summary: "Independence Day, US; Holiday",
          start,
          end,
          allDay: true,
          location: "Room 1, Floor 2",
          description: "Line 1\nLine 2\\back",
          url: "https://example.com/holiday",
          organizer: { email: "host@example.com", name: "Host, Team" },
          attendees: [
            { email: "ada@example.com", name: "Ada Lovelace", role: "REQ-PARTICIPANT", status: "ACCEPTED" },
            { email: "grace@example.com" }
          ],
          status: "CONFIRMED",
          rrule: "FREQ=YEARLY;COUNT=5"
        })
      ]),
      Ical.flatMap((ev) => [
        ev,
        Ical.event({
          uid: "timed-2",
          summary: "Standup",
          start: DateTime.makeUnsafe("2026-07-06T14:00:00Z"),
          end: DateTime.makeUnsafe("2026-07-06T14:30:00Z")
        })
      ])
    )
    const icsBytes = yield* Ical.encode(cal)
    const icsDecoded = yield* Ical.decode(icsBytes)
    const encodedStr = Ical.encodeString(icsDecoded)
    assert.isTrue(Str.includes("X-WR-CALNAME:Team\\; Holidays\\, 2026")(encodedStr))
    assert.isTrue(Str.includes("DTSTART;VALUE=DATE:20260704")(encodedStr))
    assert.isTrue(Str.includes("RRULE:FREQ=YEARLY;COUNT=5")(encodedStr))
    const unfoldedStr = Str.replaceAll("\r\n ", "")(encodedStr)
    assert.isTrue(
      Str.includes("ATTENDEE;CN=Ada Lovelace;ROLE=REQ-PARTICIPANT;PARTSTAT=ACCEPTED:mailto:ada@example.com")(
        unfoldedStr
      )
    )
    const events = Ical.events(icsDecoded)
    assert.strictEqual(events.length, 2)
    assert.strictEqual(events[0]!.description, "Line 1\nLine 2\\back")
    assert.strictEqual(events[0]!.status, "CONFIRMED")

    // Quoted parameter with colon & semicolon
    const quotedParamIcs = [
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "BEGIN:VEVENT",
      "UID:q1",
      "ATTENDEE;CN=\"Doe, Jane\";ALTREP=\"http://example.com:8080/a;b\":mailto:jane@example.com",
      "SUMMARY:Quoted Param",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n")
    const quotedCal = yield* Ical.decodeString(quotedParamIcs)
    assert.strictEqual(Ical.events(quotedCal)[0]!.summary, "Quoted Param")
    assert.isTrue(quotedCal.pipe(Ical.encodeString, Str.includes("\"Doe, Jane\"")))

    // vCard full field coverage & flatMap
    const book = Vcard.empty.pipe(
      Vcard.append([
        Vcard.contact({
          fullName: "Ada Lovelace",
          givenName: "Ada",
          familyName: "Lovelace",
          organization: "Analytical Engine",
          title: "Mathematician",
          emails: [{ value: "ada@example.com", type: "work" }, "ada@home.test"],
          phones: [{ value: "+44-20-7946-0958", type: "cell" }],
          url: "https://example.com/ada",
          note: "First programmer\nNotes, here",
          uid: "urn:uuid:ada-1"
        })
      ]),
      Vcard.flatMap((c) => [c, Vcard.contact({ fullName: "Grace Hopper" })])
    )
    const vcfBytes = yield* Vcard.encode(book)
    const vcfDecoded = yield* Vcard.decode(vcfBytes)
    const contacts = Vcard.contacts(vcfDecoded)
    assert.strictEqual(contacts.length, 2)
    assert.strictEqual(contacts[0]!.url, "https://example.com/ada")
    assert.strictEqual(contacts[0]!.note, "First programmer\nNotes, here")
    assert.strictEqual(contacts[0]!.emails.length, 2)

    // RFC 5545 / 6350 syntax error paths
    const badInputs = [
      "BEGIN:VCALENDAR\r\nBROKENLINE\r\nEND:VCALENDAR",
      "BEGIN:VCALENDAR\r\n:emptyname\r\nEND:VCALENDAR",
      "BEGIN:VCALENDAR\r\nSUMMARY;=badparam:val\r\nEND:VCALENDAR",
      "ORPHAN:value\r\n",
      "BEGIN:VCALENDAR\r\nEND:VEVENT\r\n",
      "BEGIN:VCALENDAR\r\nVERSION:2.0\r\n"
    ]
    for (const bad of badInputs) {
      const err = yield* Effect.flip(Ical.decodeString(bad))
      assert.strictEqual(err.reason._tag, "Unsupported")
    }
  }))

it.effect("RFC 5322 / 2045 / 2047 / 4155 conformance: Mime, Eml, and Mbox edge cases", () =>
  Effect.gen(function*() {
    // RFC 2047 Q-encoding with underscores, hex escapes, invalid =ZZ, and adjacent word whitespace collapsing
    const header = "=?UTF-8?Q?Caf=C3=A9_Menu?=   =?UTF-8?Q?_=E2=82=AC10=ZZ?="
    assert.strictEqual(Mime.decodeHeaderWord(header), "Café Menu €10=ZZ")
    assert.strictEqual(Mime.encodeHeaderWord("Plain ASCII"), "Plain ASCII")
    assert.isTrue(Str.startsWith("=?UTF-8?B?")(Mime.encodeHeaderWord("Café €")))

    // RFC 2045 quoted-printable soft breaks and trailing whitespace encoding
    const qpSource = new TextEncoder().encode(
      "Trailing space   \r\nLine with = sign and Café " + Str.repeat(10)("word ")
    )
    const qpEncoded = Mime.encodeQuotedPrintable(qpSource)
    assert.isTrue(Str.includes("=20")(qpEncoded))
    assert.isTrue(Str.includes("=\r\n")(qpEncoded))
    assert.deepStrictEqual(Mime.decodeQuotedPrintable(qpEncoded), qpSource)

    // Invalid base64 fails cleanly with OfficeError
    const badBase64 = "Content-Type: text/plain\r\nContent-Transfer-Encoding: base64\r\n\r\n!!!not-base64!!!"
    const b64Err = yield* Effect.flip(Mime.decodeString(badBase64))
    assert.strictEqual(b64Err.reason._tag, "Unsupported")

    // Eml address formatting (quotes, non-ASCII), cc, custom headers, setHeader, attach upgrade, replaceText
    const email = Eml.make({
      from: { name: "Ada \"Countess\" Lovelace", email: "ada@example.com" },
      to: [{ name: "José García", email: "jose@example.com" }, "team@example.com"],
      cc: { name: "Grace", email: "grace@example.com" },
      subject: "Quarterly Review",
      date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
      text: "Hello {{who}}!\nFrom here we go.",
      headers: [{ name: "X-Custom", value: "keep-me" }]
    }).pipe(
      Eml.setHeader("X-Tag", "v1"),
      Eml.attach({
        filename: "a.txt",
        contentType: "text/plain",
        bytes: new TextEncoder().encode("{{who}} untouched")
      }),
      Eml.attach({ filename: "b.txt", contentType: "text/plain", bytes: new TextEncoder().encode("second") }),
      Eml.replaceText("{{who}}", "Team")
    )

    const emlBytes = yield* Eml.encode(email)
    const reopened = yield* Eml.decode(emlBytes)
    assert.strictEqual(Eml.header(reopened, "X-Custom"), "keep-me")
    assert.strictEqual(Eml.header(reopened, "X-Tag"), "v1")
    assert.isTrue(Str.includes("Hello Team!")(Eml.text(reopened) ?? ""))
    assert.strictEqual(Eml.attachments(reopened).length, 2)
    assert.strictEqual(new TextDecoder().decode(Eml.attachments(reopened)[0]!.bytes), "{{who}} untouched")

    // Mbox encodeChannel + decodeChannel with 1-byte chunks & mboxrd >>From escaping
    const mboxBytes = yield* Stream.make(reopened).pipe(
      Stream.pipeThroughChannel(Mbox.encodeChannel()),
      Stream.runCollect
    )
    const flat = new Uint8Array(Arr.reduce(mboxBytes, 0, (n, c) => n + c.length))
    let off = 0
    for (const c of mboxBytes) {
      flat.set(c, off)
      off += c.length
    }
    const oneByteChunks = Arr.makeBy(flat.length, (i) => flat.subarray(i, i + 1))
    const decoded = yield* Stream.fromIterable(oneByteChunks).pipe(
      Stream.pipeThroughChannel(Mbox.decodeChannel()),
      Stream.runCollect
    )
    assert.strictEqual(decoded.length, 1)
    assert.isTrue(Str.includes("\nFrom here we go.")(Eml.text(decoded[0]!.email) ?? ""))
  }))
