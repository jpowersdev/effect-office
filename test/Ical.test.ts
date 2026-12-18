import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Ical from "../src/Ical.ts"

it.effect("round-trips events, folding, escaping, and preserves VTIMEZONE and VALARM", () =>
  Effect.gen(function*() {
    const raw = [
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//Test//Test//EN",
      "BEGIN:VTIMEZONE",
      "TZID:America/Los_Angeles",
      "END:VTIMEZONE",
      "BEGIN:VEVENT",
      "UID:keep-me@example.com",
      "DTSTAMP:20260514T160000Z",
      "DTSTART:20260514T160000Z",
      "SUMMARY:Folded ",
      " summary\\, with comma",
      "X-CUSTOM-PROP:stay-intact",
      "BEGIN:VALARM",
      "ACTION:DISPLAY",
      "TRIGGER:-PT10M",
      "DESCRIPTION:Soon",
      "END:VALARM",
      "END:VEVENT",
      "BEGIN:VEVENT",
      "UID:drop-me@example.com",
      "DTSTAMP:20260514T170000Z",
      "DTSTART:20260514T170000Z",
      "SUMMARY:Remove",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n")

    const calendar = yield* Ical.decodeString(raw)
    assert.strictEqual(Ical.events(calendar)[0]?.summary, "Folded summary, with comma")

    const edited = calendar.pipe(
      Ical.flatMap((node) =>
        node.uid === "drop-me@example.com"
          ? [
            Ical.event({
              uid: "added@example.com",
              summary: "All-day summit, with a very long summary line that must fold cleanly at seventy-five octets",
              start: DateTime.makeUnsafe("2026-06-01"),
              allDay: true,
              attendees: [{ name: "Ada, Lovelace", email: "ada@example.com", status: "ACCEPTED" }]
            })
          ]
          : [node]
      )
    )
    const serialized = Ical.encodeString(edited)
    // Every physical line fits within RFC 5545's 75-octet limit
    for (const physical of serialized.split("\r\n")) {
      assert.isAtMost(new TextEncoder().encode(physical).length, 75)
    }
    assert.include(serialized, "BEGIN:VTIMEZONE")
    assert.include(serialized, "X-CUSTOM-PROP:stay-intact")
    assert.include(serialized, "BEGIN:VALARM")

    const reopened = yield* Ical.decodeString(serialized)
    const items = Ical.events(reopened)
    assert.deepStrictEqual(Arr.map(items, (item) => item.uid), ["keep-me@example.com", "added@example.com"])
    assert.strictEqual(
      items[1]?.summary,
      "All-day summit, with a very long summary line that must fold cleanly at seventy-five octets"
    )
    assert.deepStrictEqual(Ical.attendees(items[1]!), [{ email: "ada@example.com", name: "Ada, Lovelace" }])
  }))

it.effect("rejects non-calendar input", () =>
  Effect.gen(function*() {
    const error = yield* Effect.flip(Ical.decodeString("BEGIN:VCARD\r\nFN:Ada\r\nEND:VCARD\r\n"))
    assert.strictEqual(error.reason._tag, "Unsupported")
  }))
