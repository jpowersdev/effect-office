import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Result from "effect/Result"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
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

it.effect("expands RRULEs with BYDAY, ordinal weekdays, EXDATE, RDATE, RECURRENCE-ID overrides, and leap/month-end edge cases", () =>
  Effect.gen(function*() {
    // 1. Weekly MWF with EXDATE + RDATE + RECURRENCE-ID override
    const cal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "standup@example.com",
          summary: "Standup",
          start: DateTime.makeUnsafe("2026-01-05T09:00:00Z"), // Monday
          end: DateTime.makeUnsafe("2026-01-05T09:30:00Z"),
          rrule: { freq: "WEEKLY", byDay: ["MO", "WE", "FR"], count: 6 },
          exdates: [DateTime.makeUnsafe("2026-01-07T09:00:00Z")], // skip Wed Jan 7
          rdates: [DateTime.makeUnsafe("2026-01-08T14:00:00Z")] // extra Thu Jan 8
        }),
        Ical.event({
          uid: "standup@example.com",
          recurrenceId: DateTime.makeUnsafe("2026-01-09T09:00:00Z"), // override Fri Jan 9
          summary: "Standup (Late)",
          start: DateTime.makeUnsafe("2026-01-09T11:00:00Z"),
          end: DateTime.makeUnsafe("2026-01-09T11:30:00Z")
        })
      ])
    )
    const reopened = yield* cal.pipe(Ical.encodeString, Ical.decodeString)
    const occs = Ical.expand(
      reopened,
      DateTime.makeUnsafe("2026-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2026-01-31T23:59:59Z")
    )
    assert.deepStrictEqual(
      Arr.map(occs, (o) => [DateTime.formatIso(o.start), o.summary]),
      [
        ["2026-01-05T09:00:00.000Z", "Standup"],
        ["2026-01-08T14:00:00.000Z", "Standup"],
        ["2026-01-09T11:00:00.000Z", "Standup (Late)"],
        ["2026-01-12T09:00:00.000Z", "Standup"],
        ["2026-01-14T09:00:00.000Z", "Standup"],
        ["2026-01-16T09:00:00.000Z", "Standup"]
      ]
    )

    // 2. Monthly ordinal (-1FR = last Friday) + 31st day skipping short months + leap day Feb 29
    const edgeCal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "last-fri@example.com",
          summary: "Last Friday",
          start: DateTime.makeUnsafe("2026-01-30T16:00:00Z"),
          rrule: { freq: "MONTHLY", byDay: ["-1FR"], count: 3 }
        }),
        Ical.event({
          uid: "month-31@example.com",
          summary: "31st",
          start: DateTime.makeUnsafe("2026-01-31T10:00:00Z"),
          rrule: { freq: "MONTHLY", count: 3 }
        }),
        Ical.event({
          uid: "leap@example.com",
          summary: "Leap Day",
          start: DateTime.makeUnsafe("2024-02-29T12:00:00Z"),
          rrule: { freq: "YEARLY", count: 2 }
        })
      ])
    )
    const lastFris = Ical.expand(
      edgeCal,
      DateTime.makeUnsafe("2026-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2026-04-01T00:00:00Z")
    ).filter((o) => o.uid === "last-fri@example.com")
    assert.deepStrictEqual(
      Arr.map(lastFris, (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2026-01-30", "2026-02-27", "2026-03-27"]
    )
    const thirtyFirsts = Ical.expand(
      edgeCal,
      DateTime.makeUnsafe("2026-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2026-06-01T00:00:00Z")
    ).filter((o) => o.uid === "month-31@example.com")
    assert.deepStrictEqual(
      Arr.map(thirtyFirsts, (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2026-01-31", "2026-03-31", "2026-05-31"]
    )
    const leaps = Ical.expand(
      edgeCal,
      DateTime.makeUnsafe("2024-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2030-01-01T00:00:00Z")
    ).filter((o) => o.uid === "leap@example.com")
    assert.deepStrictEqual(
      Arr.map(leaps, (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2024-02-29", "2028-02-29"]
    )

    // parseRRule / formatRRule round-trip
    const parsed = Ical.parseRRule("FREQ=MONTHLY;INTERVAL=2;BYDAY=2MO;COUNT=4")
    assert.isDefined(parsed)
    assert.strictEqual(Ical.formatRRule(parsed!), "FREQ=MONTHLY;INTERVAL=2;COUNT=4;BYDAY=2MO")
  }))

it.effect("round-trips VTODO, VJOURNAL, VALARM, attendeeDetails, organizer, and tzid", () =>
  Effect.gen(function*() {
    const cal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "ev1@example.com",
          summary: "Planning",
          start: DateTime.makeUnsafe("2026-03-10T10:00:00Z"),
          tzid: "America/New_York",
          organizer: { email: "lead@example.com", name: "Lead" },
          attendees: [
            { email: "dev@example.com", name: "Dev", role: "REQ-PARTICIPANT", status: "TENTATIVE", rsvp: true }
          ],
          alarms: [Ical.alarm({ action: "DISPLAY", trigger: "-PT15M", description: "Starts soon" })]
        }),
        Ical.todo({
          uid: "todo1@example.com",
          summary: "Ship Tier 2",
          due: DateTime.makeUnsafe("2026-03-15T17:00:00Z"),
          priority: 1,
          percentComplete: 75,
          status: "IN-PROCESS"
        }),
        Ical.journal({
          uid: "j1@example.com",
          summary: "Sprint Retro",
          description: "Went smoothly",
          status: "FINAL"
        })
      ])
    )
    const reopened = yield* cal.pipe(Ical.encodeString, Ical.decodeString)
    const ev = Ical.events(reopened)[0]!
    assert.strictEqual(ev.tzid, "America/New_York")
    assert.deepStrictEqual(Ical.organizer(ev), { email: "lead@example.com", name: "Lead" })
    assert.deepStrictEqual(Ical.attendeeDetails(ev), [
      { email: "dev@example.com", name: "Dev", role: "REQ-PARTICIPANT", status: "TENTATIVE", rsvp: true }
    ])
    assert.strictEqual(Ical.alarms(ev)[0]?.trigger, "-PT15M")
    assert.strictEqual(Ical.todos(reopened)[0]?.percentComplete, 75)
    assert.strictEqual(Ical.todos(reopened)[0]?.priority, 1)
    assert.strictEqual(Ical.journals(reopened)[0]?.summary, "Sprint Retro")

    // TZID converts real UTC instants <-> wall-clock time across DST
    const tzCal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "ny@example.com",
          summary: "NY 9am",
          start: DateTime.makeUnsafe("2026-01-05T14:00:00Z"),
          tzid: "America/New_York",
          rrule: { freq: "MONTHLY", byMonth: [1, 7], byMonthDay: [5] }
        })
      ])
    )
    const tzText = Ical.encodeString(tzCal)
    assert.include(tzText, "DTSTART;TZID=America/New_York:20260105T090000")
    const tzDecoded = yield* Ical.decodeString(tzText)
    assert.strictEqual(DateTime.formatIso(Ical.events(tzDecoded)[0]!.start!), "2026-01-05T14:00:00.000Z")
    const tzOccs = Ical.expand(
      tzDecoded,
      DateTime.makeUnsafe("2026-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2026-08-01T00:00:00Z")
    )
    assert.deepStrictEqual(
      Arr.map(tzOccs, (o) => DateTime.formatIso(o.start)),
      ["2026-01-05T14:00:00.000Z", "2026-07-05T13:00:00.000Z"]
    )

    // Unbounded daily event from 1990 expands in 2026, yearly BYDAY without BYMONTH, and BYSETPOS=-1
    const edgeCal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "old@example.com",
          summary: "Daily since 1990",
          start: DateTime.makeUnsafe("1990-01-01T09:00:00Z"),
          rrule: { freq: "DAILY" }
        }),
        Ical.event({
          uid: "yr-mo@example.com",
          summary: "Yearly Mondays",
          start: DateTime.makeUnsafe("2026-01-05T10:00:00Z"),
          rrule: "FREQ=YEARLY;BYDAY=MO;COUNT=6"
        }),
        Ical.event({
          uid: "last-wd@example.com",
          summary: "Last weekday",
          start: DateTime.makeUnsafe("2026-01-01T12:00:00Z"),
          rrule: "FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1;COUNT=2"
        })
      ])
    )
    const jan2026 = Ical.expand(
      edgeCal,
      DateTime.makeUnsafe("2026-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2026-02-28T23:59:59Z")
    )
    assert.strictEqual(Arr.filter(jan2026, (o) => o.uid === "old@example.com").length, 59)
    assert.strictEqual(Arr.filter(jan2026, (o) => o.uid === "yr-mo@example.com").length, 6)
    assert.deepStrictEqual(
      Arr.map(Arr.filter(jan2026, (o) => o.uid === "last-wd@example.com"), (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2026-01-30", "2026-02-27"]
    )

    // Unbounded multi-day recurrence overlapping range start is preserved; YEARLY BYMONTHDAY enumerates all 12 months
    const multiDayCal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "multiday@example.com",
          summary: "Long Weekend",
          start: DateTime.makeUnsafe("2024-03-01T09:00:00Z"),
          end: DateTime.makeUnsafe("2024-03-04T17:00:00Z"),
          rrule: { freq: "WEEKLY" }
        }),
        Ical.event({
          uid: "yr-mday@example.com",
          summary: "First of Month",
          start: DateTime.makeUnsafe("2024-01-01T10:00:00Z"),
          rrule: "FREQ=YEARLY;BYMONTHDAY=1;COUNT=3"
        }),
        Ical.event({
          uid: "fri13@example.com",
          summary: "Friday the 13th",
          start: DateTime.makeUnsafe("2024-01-01T10:00:00Z"),
          rrule: "FREQ=YEARLY;BYDAY=FR;BYMONTHDAY=13"
        })
      ])
    )
    const mondayOverlap = Ical.expand(
      multiDayCal,
      DateTime.makeUnsafe("2024-03-04T00:00:00Z"),
      DateTime.makeUnsafe("2024-03-04T23:59:59Z")
    )
    assert.deepStrictEqual(
      Arr.map(
        Arr.filter(mondayOverlap, (o) => o.uid === "multiday@example.com"),
        (o) => DateTime.formatIsoDateUtc(o.start)
      ),
      ["2024-03-01"]
    )
    const year2024 = Ical.expand(
      multiDayCal,
      DateTime.makeUnsafe("2024-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2024-12-31T23:59:59Z")
    )
    assert.deepStrictEqual(
      Arr.map(Arr.filter(year2024, (o) => o.uid === "yr-mday@example.com"), (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2024-01-01", "2024-02-01", "2024-03-01"]
    )
    assert.deepStrictEqual(
      Arr.map(Arr.filter(year2024, (o) => o.uid === "fri13@example.com"), (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2024-09-13", "2024-12-13"]
    )

    // Standalone RECURRENCE-ID override without DTEND inherits master's duration even when master's original date is out of window
    const overrideCal = yield* Ical.decodeString([
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//test//EN",
      "BEGIN:VEVENT",
      "UID:standup-override@example.com",
      "SUMMARY:Workshop",
      "DTSTART:20240101T100000Z",
      "DTEND:20240101T120000Z",
      "RRULE:FREQ=DAILY;COUNT=5",
      "END:VEVENT",
      "BEGIN:VEVENT",
      "UID:standup-override@example.com",
      "RECURRENCE-ID:20240103T100000Z",
      "SUMMARY:Moved Workshop",
      "DTSTART:20240101T150000Z",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n"))
    const narrowQuery = Ical.expand(
      overrideCal,
      DateTime.makeUnsafe("2024-01-01T16:00:00Z"),
      DateTime.makeUnsafe("2024-01-01T16:30:00Z")
    )
    assert.strictEqual(narrowQuery.length, 1)
    assert.strictEqual(narrowQuery[0]?.summary, "Moved Workshop")
    assert.strictEqual(DateTime.formatIso(narrowQuery[0]!.end!), "2024-01-01T17:00:00.000Z")

    // Long 30-year daily window (1990..2020 = 10,958 days) is not silently truncated at 10,000
    const thirtyYr = Ical.expand(
      Ical.empty.pipe(
        Ical.append([
          Ical.event({
            uid: "daily-30yr@example.com",
            summary: "Daily",
            start: DateTime.makeUnsafe("1990-01-01T09:00:00Z"),
            rrule: { freq: "DAILY" }
          })
        ])
      ),
      DateTime.makeUnsafe("1990-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2020-01-01T23:59:59Z")
    )
    assert.strictEqual(thirtyYr.length, 10958)
    assert.strictEqual(DateTime.formatIsoDateUtc(thirtyYr[thirtyYr.length - 1]!.start), "2020-01-01")

    // Sparse counted recurrence (leap days) does not truncate early, and huge INTERVAL does not throw Invalid date
    const sparseAndHuge = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "leap-40@example.com",
          summary: "Leap Day",
          start: DateTime.makeUnsafe("2000-02-29T09:00:00Z"),
          rrule: "FREQ=DAILY;BYMONTH=2;BYMONTHDAY=29;COUNT=40"
        }),
        Ical.event({
          uid: "huge-interval@example.com",
          summary: "Once",
          start: DateTime.makeUnsafe("2000-01-01T09:00:00Z"),
          rrule: "FREQ=DAILY;INTERVAL=100000000;COUNT=2"
        })
      ])
    )
    const twoCenturies = Ical.expand(
      sparseAndHuge,
      DateTime.makeUnsafe("2000-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2200-12-31T23:59:59Z")
    )
    assert.strictEqual(Arr.filter(twoCenturies, (o) => o.uid === "leap-40@example.com").length, 40)
    assert.strictEqual(Arr.filter(twoCenturies, (o) => o.uid === "huge-interval@example.com").length, 1)

    // RFC 5545 §3.3.10: skip nonexistent DST spring-forward local time without consuming COUNT
    const dstGapCal = yield* Ical.decodeString([
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//test//EN",
      "BEGIN:VEVENT",
      "UID:dst-gap@example.com",
      "SUMMARY:2:30am NY",
      "DTSTART;TZID=America/New_York:20260307T023000",
      "RRULE:FREQ=DAILY;COUNT=3",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n"))
    const dstGapOccs = Ical.expand(
      dstGapCal,
      DateTime.makeUnsafe("2026-03-01T00:00:00Z"),
      DateTime.makeUnsafe("2026-03-20T00:00:00Z")
    )
    assert.deepStrictEqual(
      Arr.map(dstGapOccs, (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2026-03-07", "2026-03-09", "2026-03-10"]
    )

    // Counted recurrence over >500k daily steps reaches full COUNT, and Date-max BYDAY + huge WEEKLY interval never throw
    const longCounted = Ical.expand(
      Ical.empty.pipe(
        Ical.append([
          Ical.event({
            uid: "mon-75k@example.com",
            summary: "Mondays",
            start: DateTime.makeUnsafe("2000-01-03T09:00:00Z"),
            rrule: "FREQ=DAILY;BYDAY=MO;COUNT=75000"
          })
        ])
      ),
      DateTime.makeUnsafe("2000-01-01T00:00:00Z"),
      DateTime.makeUnsafe("3500-12-31T23:59:59Z")
    )
    assert.strictEqual(longCounted.length, 75000)

    const maxBoundCal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "thanksgiving@example.com",
          summary: "Thanksgiving",
          start: DateTime.makeUnsafe("2000-11-23T12:00:00Z"),
          rrule: "FREQ=YEARLY;BYMONTH=11;BYDAY=4TH"
        }),
        Ical.event({
          uid: "weekly-huge@example.com",
          summary: "Weekly Once",
          start: DateTime.makeUnsafe("2000-01-03T09:00:00Z"),
          rrule: "FREQ=WEEKLY;INTERVAL=1000000000000;COUNT=2"
        })
      ])
    )
    const maxBoundOccs = Ical.expand(
      maxBoundCal,
      DateTime.makeUnsafe(0),
      DateTime.makeUnsafe(8_640_000_000_000_000)
    )
    assert.isTrue(Arr.filter(maxBoundOccs, (o) => o.uid === "thanksgiving@example.com").length > 200_000)
    assert.strictEqual(Arr.filter(maxBoundOccs, (o) => o.uid === "weekly-huge@example.com").length, 1)

    // RFC 5545 §3.6.1: DURATION, implicit 1-day VALUE=DATE, exclusive DTEND overlap, Date-max end guard, and COUNT ceiling
    const durCal = yield* Ical.decodeString([
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//test//EN",
      "BEGIN:VEVENT",
      "UID:allday@example.com",
      "SUMMARY:Holiday",
      "DTSTART;VALUE=DATE:20260601",
      "END:VEVENT",
      "BEGIN:VEVENT",
      "UID:dur3h@example.com",
      "SUMMARY:3h Workshop",
      "DTSTART:20260601T100000Z",
      "DURATION:PT3H",
      "END:VEVENT",
      "BEGIN:VEVENT",
      "UID:ends-noon@example.com",
      "SUMMARY:Morning",
      "DTSTART:20260601T100000Z",
      "DTEND:20260601T120000Z",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n"))
    const atNoon = Ical.expand(
      durCal,
      DateTime.makeUnsafe("2026-06-01T12:00:00Z"),
      DateTime.makeUnsafe("2026-06-01T12:30:00Z")
    )
    assert.deepStrictEqual(
      Arr.sort(Arr.map(atNoon, (o) => o.uid ?? ""), Str.Order),
      ["allday@example.com", "dur3h@example.com"]
    )

    // Date-max expansion with nonzero DTEND duration does not throw Invalid date
    const maxDayMinus1 = 8_640_000_000_000_000 - 86_400_000
    const maxWithDur = Ical.expand(
      Ical.empty.pipe(
        Ical.append([
          Ical.event({
            uid: "max-dur@example.com",
            summary: "Midnight 1h",
            start: DateTime.makeUnsafe("2026-01-01T00:00:00Z"),
            end: DateTime.makeUnsafe("2026-01-01T01:00:00Z"),
            rrule: { freq: "DAILY" }
          })
        ])
      ),
      DateTime.makeUnsafe(maxDayMinus1),
      DateTime.makeUnsafe(8_640_000_000_000_000)
    )
    assert.strictEqual(maxWithDur.length, 2)
    assert.isUndefined(maxWithDur[1]?.end)

    // RFC 5545 §3.3.6 / §3.8.5.3: nominal day/week DURATION preserves local wall clock across DST
    const dstDurCal = yield* Ical.decodeString([
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//test//EN",
      "BEGIN:VEVENT",
      "UID:spring-p1d@example.com",
      "SUMMARY:Spring 1D",
      "DTSTART;TZID=America/New_York:20260307T120000",
      "DURATION:P1D",
      "END:VEVENT",
      "BEGIN:VEVENT",
      "UID:fall-p1d@example.com",
      "SUMMARY:Fall 1D",
      "DTSTART;TZID=America/New_York:20261031T120000",
      "DURATION:P1D",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n"))
    const springOccs = Ical.expand(
      dstDurCal,
      DateTime.makeUnsafe("2026-03-07T00:00:00Z"),
      DateTime.makeUnsafe("2026-03-09T00:00:00Z")
    )
    assert.strictEqual(springOccs.length, 1)
    assert.strictEqual(DateTime.formatIso(springOccs[0]!.end!), "2026-03-08T16:00:00.000Z")
    assert.strictEqual(
      Ical.expand(
        dstDurCal,
        DateTime.makeUnsafe("2026-03-08T16:30:00Z"),
        DateTime.makeUnsafe("2026-03-08T17:00:00Z")
      ).length,
      0
    )
    const fallOccs = Ical.expand(
      dstDurCal,
      DateTime.makeUnsafe("2026-10-31T00:00:00Z"),
      DateTime.makeUnsafe("2026-11-02T00:00:00Z")
    )
    assert.strictEqual(fallOccs.length, 1)
    assert.strictEqual(DateTime.formatIso(fallOccs[0]!.end!), "2026-11-01T17:00:00.000Z")
    assert.strictEqual(
      Ical.expand(
        dstDurCal,
        DateTime.makeUnsafe("2026-11-01T16:30:00Z"),
        DateTime.makeUnsafe("2026-11-01T17:00:00Z")
      ).length,
      1
    )

    // RFC 5545 YEARLY with ordinal BYDAY + BYMONTHDAY (no BYMONTH): yearly ordinal intersected with month days
    const yearlyOrdCal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "first-mon-year@example.com",
          summary: "First Monday of Year",
          start: DateTime.makeUnsafe("2026-01-05T09:00:00Z"),
          rrule: "FREQ=YEARLY;BYDAY=1MO;BYMONTHDAY=1,2,3,4,5,6,7;COUNT=3"
        })
      ])
    )
    const yearlyOrdOccs = Ical.expand(
      yearlyOrdCal,
      DateTime.makeUnsafe("2026-01-01T00:00:00Z"),
      DateTime.makeUnsafe("2030-01-01T00:00:00Z")
    )
    assert.deepStrictEqual(
      Arr.map(yearlyOrdOccs, (o) => DateTime.formatIsoDateUtc(o.start)),
      ["2026-01-05", "2027-01-04", "2028-01-03"]
    )

    // RFC 6868 reversible quoting: organizer/attendee names with embedded quotes round-trip cleanly
    const quotedParamCal = Ical.empty.pipe(
      Ical.append([
        Ical.event({
          uid: "quoted-cn@example.com",
          summary: "Quote Test",
          start: DateTime.makeUnsafe("2026-06-01T10:00:00Z"),
          organizer: { email: "pat@example.com", name: "Pat 6\" Smith" },
          attendees: [{ email: "bob@example.com", name: "Bob \"Bobby" }]
        })
      ])
    )
    const reopenedQuotedParam = yield* quotedParamCal.pipe(Ical.encodeString, Ical.decodeString)
    const quotedEv = Ical.events(reopenedQuotedParam)[0]!
    assert.deepStrictEqual(Ical.organizer(quotedEv), { email: "pat@example.com", name: "Pat 6\" Smith" })
    assert.strictEqual(Ical.attendeeDetails(quotedEv)[0]?.name, "Bob \"Bobby")

    // Years 0000-0099 preserve exact year during RRULE expansion (not remapped to 1900-1999 by Date.UTC)
    const earlyCal = yield* Ical.decodeString([
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//Test//EN",
      "BEGIN:VEVENT",
      "UID:year99@example.com",
      "DTSTART:00990101T090000Z",
      "RRULE:FREQ=DAILY;COUNT=2",
      "SUMMARY:Year 99",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n"))
    const earlyOccs = Ical.expand(
      earlyCal,
      DateTime.makeUnsafe("0099-01-01T00:00:00Z"),
      DateTime.makeUnsafe("0099-01-03T00:00:00Z")
    )
    assert.deepStrictEqual(
      Arr.map(earlyOccs, (o) => DateTime.formatIso(o.start)),
      ["0099-01-01T09:00:00.000Z", "0099-01-02T09:00:00.000Z"]
    )
  }))

it.effect("streams iCalendar items via decodeStream, encodeStream, decodeChannel, and encodeChannel across tiny chunks", () =>
  Effect.gen(function*() {
    const items: ReadonlyArray<Ical.CalendarItem> = [
      ...Arr.makeBy(50, (i) =>
        Ical.event({
          uid: `ev-${i + 1}@example.com`,
          summary: `Event Café ${i + 1}`,
          start: DateTime.makeUnsafe("2026-06-01T10:00:00Z"),
          end: DateTime.makeUnsafe("2026-06-01T11:00:00Z"),
          description: `Long folded text for event ${
            i + 1
          } with nested-looking markers BEGIN:VEVENT END:VEVENT across fold lines.`,
          alarms: [Ical.alarm({ action: "DISPLAY", trigger: "-PT15M", description: "Reminder" })]
        })),
      Ical.todo({
        uid: "todo-1@example.com",
        summary: "Ship streaming Ical",
        status: "IN-PROCESS"
      }),
      Ical.journal({
        uid: "journal-1@example.com",
        summary: "Release notes draft",
        description: "All streaming channels verified."
      })
    ]

    // Encode via encodeChannel, slice into 7-byte chunks, decode via decodeChannel
    const chunks = yield* Stream.fromIterable(items).pipe(
      Stream.pipeThroughChannel(Ical.encodeChannel({ name: "Streamed Calendar" })),
      Stream.runCollect
    )
    const total = chunks.reduce((n, c) => n + c.length, 0)
    const fullBytes = new Uint8Array(total)
    let off = 0
    for (const c of chunks) {
      fullBytes.set(c, off)
      off += c.length
    }

    // Verify full encoded output is also valid for Ical.decode
    const fullCal = yield* Ical.decode(fullBytes)
    assert.strictEqual(Ical.events(fullCal).length, 50)
    assert.strictEqual(Ical.todos(fullCal).length, 1)
    assert.strictEqual(Ical.journals(fullCal).length, 1)

    // Now stream-decode from 7-byte chunks via decodeChannel
    const tinyChunks: Array<Uint8Array> = []
    for (let i = 0; i < fullBytes.length; i += 7) {
      tinyChunks.push(fullBytes.subarray(i, Math.min(i + 7, fullBytes.length)))
    }
    const decodedItems = yield* Stream.fromIterable(tinyChunks).pipe(
      Stream.pipeThroughChannel(Ical.decodeChannel()),
      Stream.runCollect
    )
    assert.strictEqual(decodedItems.length, 52)
    assert.strictEqual(decodedItems[0]?._tag, "EventNode")
    if (decodedItems[0]?._tag === "EventNode") {
      assert.strictEqual(decodedItems[0].summary, "Event Café 1")
      assert.strictEqual(Ical.alarms(decodedItems[0]).length, 1)
    }
    assert.strictEqual(decodedItems[50]?._tag, "TodoNode")
    assert.strictEqual(decodedItems[51]?._tag, "JournalNode")

    // Handles VTIMEZONE + empty stream + unclosed component errors
    const withTz = new TextEncoder().encode(
      [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "BEGIN:VTIMEZONE",
        "TZID:America/Los_Angeles",
        "BEGIN:STANDARD",
        "TZOFFSETFROM:-0700",
        "TZOFFSETTO:-0800",
        "END:STANDARD",
        "END:VTIMEZONE",
        "BEGIN:VEVENT",
        "UID:tz-ev@example.com",
        "DTSTART:20260601T100000Z",
        "SUMMARY:After TZ",
        "END:VEVENT",
        "END:VCALENDAR"
      ].join("\r\n")
    )
    const tzDecoded = yield* Stream.make(withTz).pipe(Ical.decodeStream, Stream.runCollect)
    assert.strictEqual(tzDecoded.length, 1)
    assert.strictEqual(tzDecoded[0]?._tag, "EventNode")

    const emptyOut = yield* Stream.empty.pipe(Ical.decodeStream, Stream.runCollect)
    assert.strictEqual(emptyOut.length, 0)

    const unclosedRes = yield* Stream.make(
      new TextEncoder().encode("BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:bad\r\nEND:VCALENDAR\r\n")
    ).pipe(Ical.decodeStream, Stream.runCollect, Effect.result)
    assert.isTrue(Result.isFailure(unclosedRes))
    if (Result.isFailure(unclosedRes)) assert.strictEqual(unclosedRes.failure.reason._tag, "Unsupported")

    // Round 1 regression checks: folded BEGIN:VEVENT and chunk-independent Stream.take(1) before bogus tail
    const foldedAndBogus = new TextEncoder().encode(
      [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "BEGIN:VE",
        " VENT",
        "UID:folded@example.com",
        "DTSTART:20260601T100000Z",
        "SUMMARY:Folded Marker",
        "END:VEVENT",
        "END:VCALENDAR",
        "bogus"
      ].join("\r\n") + "\r\n"
    )
    const takenEvent = yield* Stream.make(foldedAndBogus).pipe(Ical.decodeStream, Stream.take(1), Stream.runCollect)
    assert.strictEqual(takenEvent.length, 1)
    assert.strictEqual(takenEvent[0]?._tag, "EventNode")
    if (takenEvent[0]?._tag === "EventNode") {
      assert.strictEqual(takenEvent[0].summary, "Folded Marker")
    }

    // Round 2 regression checks: completed END:VEVENT emits immediately on open streams and before upstream errors/overflow
    const liveEventBytes = new TextEncoder().encode(
      "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:live@example.com\r\nDTSTART:20260601T100000Z\r\nSUMMARY:Live Event\r\nEND:VEVENT\r\n"
    )
    const liveTaken = yield* Stream.concat(Stream.make(liveEventBytes), Stream.never).pipe(
      Ical.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(liveTaken.length, 1)
    assert.strictEqual(liveTaken[0]?._tag, "EventNode")
    if (liveTaken[0]?._tag === "EventNode") assert.strictEqual(liveTaken[0].summary, "Live Event")

    const errTaken = yield* Stream.concat(Stream.make(liveEventBytes), Stream.fail("upstream-err")).pipe(
      Ical.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(errTaken.length, 1)

    const paddedEventBytes = new TextEncoder().encode(
      `BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:pad@example.com\r\nDTSTART:20260601T100000Z\r\nSUMMARY:Padded\r\nEND:VEVENT${
        " ".repeat(300)
      }\r\n`
    )
    const paddedEventTaken = yield* Stream.concat(Stream.make(paddedEventBytes), Stream.fail("upstream-err")).pipe(
      Ical.decodeStream,
      Stream.take(1),
      Stream.runCollect
    )
    assert.strictEqual(paddedEventTaken.length, 1)
  }))
