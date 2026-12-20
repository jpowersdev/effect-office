/**
 * Create, edit, and expand iCalendar (`.ics`) files (RFC 5545).
 *
 * A `Calendar` is an immutable value holding `VEVENT`, `VTODO`, `VJOURNAL`,
 * `VALARM`, and `VTIMEZONE` components. Existing items come back as `*Node`
 * values that keep their original properties and alarms untouched.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Cause from "effect/Cause"
import * as Channel from "effect/Channel"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Pull from "effect/Pull"
import * as Result from "effect/Result"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import {
  type Component,
  type ContentLine,
  escapeText,
  formatComponents,
  getLine,
  getLines,
  getParam,
  line,
  maxStreamComponentChars,
  maxStreamNestingDepth,
  parseComponents,
  parseUnfoldedComponents,
  streamLogicalLines,
  unescapeText
} from "./internal/contentLines.ts"
import { utf8Decode, utf8Encode } from "./internal/text.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

/**
 * An iCalendar file (`VCALENDAR`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Calendar extends Pipeable.Pipeable {
  readonly _tag: "Calendar"
  readonly component: Component
}

/**
 * A weekday code in an RFC 5545 recurrence rule.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Weekday = "MO" | "TU" | "WE" | "TH" | "FR" | "SA" | "SU"

/**
 * Structured RFC 5545 recurrence rule (`RRULE`).
 *
 * **Details**
 *
 * `byDay` entries may be plain weekdays (`"MO"`, `"FR"`) or ordinal weekdays
 * (`"2MO"` for second Monday, `"-1FR"` for last Friday).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface RRule {
  readonly freq: "DAILY" | "WEEKLY" | "MONTHLY" | "YEARLY"
  readonly interval?: number | undefined
  readonly count?: number | undefined
  readonly until?: DateTime.Utc | undefined
  readonly byDay?: ReadonlyArray<string> | undefined
  readonly byMonthDay?: ReadonlyArray<number> | undefined
  readonly byMonth?: ReadonlyArray<number> | undefined
  readonly bySetPos?: ReadonlyArray<number> | undefined
  readonly wkst?: Weekday | undefined
}

/**
 * An alarm reminder (`VALARM`) attached to an event or to-do.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Alarm {
  readonly _tag: "Alarm"
  readonly action: "DISPLAY" | "EMAIL" | "AUDIO"
  readonly trigger: string
  readonly description?: string | undefined
  readonly summary?: string | undefined
}

/**
 * A person invited to an event.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Attendee {
  readonly email: string
  readonly name?: string | undefined
  readonly role?: "REQ-PARTICIPANT" | "OPT-PARTICIPANT" | "NON-PARTICIPANT" | undefined
  readonly status?: "NEEDS-ACTION" | "ACCEPTED" | "DECLINED" | "TENTATIVE" | undefined
  readonly rsvp?: boolean | undefined
}

/**
 * A new calendar event (`VEVENT`).
 *
 * **Details**
 *
 * Set `allDay: true` to emit `VALUE=DATE` start/end dates. `stamp` defaults to
 * `start` so generated `.ics` files are deterministic.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Event {
  readonly _tag: "Event"
  readonly uid: string
  readonly summary: string
  readonly start: DateTime.Utc
  readonly end?: DateTime.Utc | undefined
  readonly stamp?: DateTime.Utc | undefined
  readonly allDay?: boolean | undefined
  readonly tzid?: string | undefined
  readonly location?: string | undefined
  readonly description?: string | undefined
  readonly url?: string | undefined
  readonly organizer?: { readonly email: string; readonly name?: string | undefined } | undefined
  readonly attendees?: ReadonlyArray<Attendee> | undefined
  readonly status?: "TENTATIVE" | "CONFIRMED" | "CANCELLED" | undefined
  readonly rrule?: string | RRule | undefined
  readonly exdates?: ReadonlyArray<DateTime.Utc> | undefined
  readonly rdates?: ReadonlyArray<DateTime.Utc> | undefined
  readonly recurrenceId?: DateTime.Utc | undefined
  readonly alarms?: ReadonlyArray<Alarm> | undefined
}

/**
 * A new to-do item (`VTODO`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Todo {
  readonly _tag: "Todo"
  readonly uid: string
  readonly summary: string
  readonly due?: DateTime.Utc | undefined
  readonly start?: DateTime.Utc | undefined
  readonly stamp?: DateTime.Utc | undefined
  readonly status?: "NEEDS-ACTION" | "IN-PROCESS" | "COMPLETED" | "CANCELLED" | undefined
  readonly priority?: number | undefined
  readonly percentComplete?: number | undefined
  readonly description?: string | undefined
  readonly alarms?: ReadonlyArray<Alarm> | undefined
}

/**
 * A to-do item already in a calendar (`VTODO`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TodoNode {
  readonly _tag: "TodoNode"
  readonly uid: string | undefined
  readonly summary: string | undefined
  readonly due: DateTime.Utc | undefined
  readonly start: DateTime.Utc | undefined
  readonly status: string | undefined
  readonly priority: number | undefined
  readonly percentComplete: number | undefined
  readonly description: string | undefined
  readonly component: Component
}

/**
 * A new journal entry (`VJOURNAL`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Journal {
  readonly _tag: "Journal"
  readonly uid: string
  readonly summary: string
  readonly start?: DateTime.Utc | undefined
  readonly stamp?: DateTime.Utc | undefined
  readonly description?: string | undefined
  readonly status?: "DRAFT" | "FINAL" | "CANCELLED" | undefined
}

/**
 * A journal entry already in a calendar (`VJOURNAL`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface JournalNode {
  readonly _tag: "JournalNode"
  readonly uid: string | undefined
  readonly summary: string | undefined
  readonly start: DateTime.Utc | undefined
  readonly description: string | undefined
  readonly status: string | undefined
  readonly component: Component
}

/**
 * An event that is already in a calendar, keeping all its raw properties and child
 * components (such as `VALARM`) untouched when preserved.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface EventNode {
  readonly _tag: "EventNode"
  readonly uid: string | undefined
  readonly summary: string | undefined
  readonly start: DateTime.Utc | undefined
  readonly end: DateTime.Utc | undefined
  readonly location: string | undefined
  readonly description: string | undefined
  readonly status: string | undefined
  readonly rrule?: string | undefined
  readonly recurrenceId?: DateTime.Utc | undefined
  readonly tzid?: string | undefined
  readonly component: Component
}

/**
 * A concrete occurrence produced by `Ical.expand`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Occurrence {
  readonly uid: string | undefined
  readonly summary: string | undefined
  readonly start: DateTime.Utc
  readonly end: DateTime.Utc | undefined
  readonly location: string | undefined
  readonly description: string | undefined
  readonly status: string | undefined
  readonly recurring: boolean
  readonly event: EventNode
}

const make = (component: Component): Calendar => ({
  _tag: "Calendar",
  component,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * Creates a new calendar event.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const event = (options: Omit<Event, "_tag">): Event => ({ _tag: "Event", ...options })

/**
 * Creates a `VALARM` reminder component.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const alarm = (options: Omit<Alarm, "_tag">): Alarm => ({ _tag: "Alarm", ...options })

/**
 * Creates a `VTODO` task component.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const todo = (options: Omit<Todo, "_tag">): Todo => ({ _tag: "Todo", ...options })

/**
 * Creates a `VJOURNAL` entry component.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const journal = (options: Omit<Journal, "_tag">): Journal => ({ _tag: "Journal", ...options })

/**
 * An empty iCalendar 2.0 calendar.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Calendar = make({
  name: "VCALENDAR",
  lines: [
    line("VERSION", "2.0"),
    line("PRODID", "-//jpowersdev//effect-office//EN"),
    line("CALSCALE", "GREGORIAN")
  ],
  children: []
})

/**
 * Sets the calendar display name (`X-WR-CALNAME`).
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setName: {
  (name: string): (self: Calendar) => Calendar
  (self: Calendar, name: string): Calendar
} = dual(2, (self: Calendar, name: string): Calendar => {
  const without = Arr.filter(self.component.lines, (item) => item.name !== "X-WR-CALNAME")
  return make({
    ...self.component,
    lines: [...without, line("X-WR-CALNAME", escapeText(name))]
  })
})

const formatUtcDateTime = (date: DateTime.Utc): string =>
  date.pipe(
    DateTime.formatIso,
    Str.replace(/\.\d+Z$/, "Z"),
    Str.replaceAll("-", ""),
    Str.replaceAll(":", "")
  )

const pad2 = (n: number): string => Str.padStart(2, "0")(String(n))
const pad4 = (n: number): string => Str.padStart(4, "0")(String(n))

const formatLocalDateTime = (date: DateTime.Utc, tzid?: string): string => {
  const zoned = tzid === undefined ? Option.none() : DateTime.setZoneNamed(date, tzid)
  const parts = Option.isSome(zoned) ? DateTime.toParts(zoned.value) : DateTime.toPartsUtc(date)
  return `${pad4(parts.year)}${pad2(parts.month)}${pad2(parts.day)}T${pad2(parts.hour)}${pad2(parts.minute)}${
    pad2(parts.second)
  }`
}

const formatDateOnly = (date: DateTime.Utc): string => date.pipe(DateTime.formatIsoDateUtc, Str.replaceAll("-", ""))

const maxDateMs = 8_640_000_000_000_000

const isValidEpochMs = (ms: number): boolean =>
  Number.isFinite(ms) && Num.between(ms, { minimum: -maxDateMs, maximum: maxDateMs })

const makeUtcMs = (y: number, m1: number, d: number, hh: number, mm: number, ss: number): number =>
  y >= 0 && y < 100
    ? Option.match(DateTime.make({ year: y, month: m1, day: d, hour: hh, minute: mm, second: ss }), {
      onNone: () => Number.NaN,
      onSome: DateTime.toEpochMillis
    })
    : Date.UTC(y, m1 - 1, d, hh, mm, ss)

const wallClockToUtcMs = (
  y: number,
  m1: number,
  d: number,
  hh: number,
  mm: number,
  ss: number,
  tzid?: string
): number => {
  const wallUtcMs = makeUtcMs(y, m1, d, hh, mm, ss)
  if (tzid === undefined) return wallUtcMs
  const zoned = DateTime.makeZoned(wallUtcMs, { timeZone: tzid, adjustForTimeZone: true })
  return Option.isSome(zoned) ? DateTime.toEpochMillis(zoned.value) : wallUtcMs
}

const wallClockToUtcMsStrict = (
  y: number,
  m1: number,
  d: number,
  hh: number,
  mm: number,
  ss: number,
  tzid?: string
): number | undefined => {
  const wallUtcMs = makeUtcMs(y, m1, d, hh, mm, ss)
  if (!isValidEpochMs(wallUtcMs)) return undefined
  if (tzid === undefined) return wallUtcMs
  const zoned = DateTime.makeZoned(wallUtcMs, { timeZone: tzid, adjustForTimeZone: true })
  if (Option.isNone(zoned)) return wallUtcMs
  const parts = DateTime.toParts(zoned.value)
  if (
    parts.year !== y || parts.month !== m1 || parts.day !== d ||
    parts.hour !== hh || parts.minute !== mm || parts.second !== ss
  ) {
    return undefined
  }
  const ms = DateTime.toEpochMillis(zoned.value)
  return isValidEpochMs(ms) ? ms : undefined
}

const parseIcalDate = (raw: string | undefined, tzid?: string): DateTime.Utc | undefined => {
  if (raw === undefined) return undefined
  const dateTime = /^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})(Z?)$/i.exec(raw)
  if (dateTime !== null) {
    const [, y, m, d, hh, mm, ss, z] = dateTime
    if (Str.toUpperCase(z ?? "") === "Z" || tzid === undefined) {
      return Option.getOrUndefined(DateTime.make(`${y}-${m}-${d}T${hh}:${mm}:${ss}Z`))
    }
    const ms = wallClockToUtcMs(Number(y), Number(m), Number(d), Number(hh), Number(mm), Number(ss), tzid)
    return DateTime.makeUnsafe(ms)
  }
  const dateOnly = /^(\d{4})(\d{2})(\d{2})$/.exec(raw)
  if (dateOnly !== null) {
    const [, y, m, d] = dateOnly
    return Option.getOrUndefined(DateTime.make(`${y}-${m}-${d}T00:00:00Z`))
  }
  return undefined
}

const parseDateLine = (item: ContentLine | undefined): DateTime.Utc | undefined => {
  if (item === undefined) return undefined
  return parseIcalDate(item.value, getParam(item, "TZID")[0])
}

const isWeekday = (v: string): v is Weekday =>
  v === "MO" || v === "TU" || v === "WE" || v === "TH" || v === "FR" || v === "SA" || v === "SU"

/**
 * Parses an RFC 5545 `RRULE` string into a structured `RRule`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.2.0
 */
export const parseRRule = (raw: string): RRule | undefined => {
  const parts = new Map<string, string>()
  for (const segment of Str.split(";")(Str.trim(raw))) {
    const eq = Option.getOrUndefined(Str.indexOf("=")(segment))
    if (eq === undefined) continue
    const k = Str.toUpperCase(Str.trim(Str.slice(0, eq)(segment)))
    const v = Str.trim(Str.slice(eq + 1)(segment))
    if (k.length > 0 && v.length > 0) parts.set(k, v)
  }
  const freqRaw = parts.get("FREQ")
  const freqUpper: string | undefined = freqRaw === undefined ? undefined : Str.toUpperCase(freqRaw)
  if (freqUpper !== "DAILY" && freqUpper !== "WEEKLY" && freqUpper !== "MONTHLY" && freqUpper !== "YEARLY") {
    return undefined
  }
  const freq: RRule["freq"] = freqUpper
  const parseInts = (s: string | undefined): ReadonlyArray<number> | undefined => {
    if (s === undefined) return undefined
    const nums = Arr.flatMap(Str.split(",")(s), (tok) => {
      const n = Num.parse(Str.trim(tok))
      return Option.isSome(n) ? [Math.trunc(n.value)] : []
    })
    return nums.length > 0 ? nums : undefined
  }
  const intervalRaw = parts.get("INTERVAL")
  const interval = intervalRaw === undefined ? undefined : Option.getOrUndefined(Num.parse(intervalRaw))
  const countRaw = parts.get("COUNT")
  const count = countRaw === undefined ? undefined : Option.getOrUndefined(Num.parse(countRaw))
  const untilRaw = parts.get("UNTIL")
  const until = untilRaw !== undefined && /^\d{8}$/.test(untilRaw)
    ? parseIcalDate(`${untilRaw}T235959Z`)
    : parseIcalDate(untilRaw)
  const byDayRaw = parts.get("BYDAY")
  const byDay = byDayRaw === undefined
    ? undefined
    : Arr.filter(Arr.map(Str.split(",")(byDayRaw), (d) => Str.toUpperCase(Str.trim(d))), Str.isNonEmpty)
  const byMonthDay = parseInts(parts.get("BYMONTHDAY"))
  const byMonth = parseInts(parts.get("BYMONTH"))
  const bySetPos = parseInts(parts.get("BYSETPOS"))
  const wkstRaw = parts.get("WKST")
  const wkst = wkstRaw !== undefined && isWeekday(Str.toUpperCase(wkstRaw))
    ? (Str.toUpperCase(wkstRaw) as Weekday)
    : undefined
  return {
    freq,
    ...(interval !== undefined && interval >= 1 ? { interval: Math.trunc(interval) } : {}),
    ...(count !== undefined && count >= 0 ? { count: Math.trunc(count) } : {}),
    ...(until !== undefined ? { until } : {}),
    ...(byDay !== undefined && byDay.length > 0 ? { byDay } : {}),
    ...(byMonthDay !== undefined ? { byMonthDay } : {}),
    ...(byMonth !== undefined ? { byMonth } : {}),
    ...(bySetPos !== undefined ? { bySetPos } : {}),
    ...(wkst !== undefined ? { wkst } : {})
  }
}

/**
 * Formats a structured `RRule` into an RFC 5545 `RRULE` value string.
 *
 * @stability experimental
 * @category encoding
 * @since 0.2.0
 */
export const formatRRule = (rule: RRule, allDay?: boolean): string => {
  const parts: Array<string> = [`FREQ=${rule.freq}`]
  if (rule.interval !== undefined && rule.interval > 1) parts.push(`INTERVAL=${Math.trunc(rule.interval)}`)
  if (rule.count !== undefined) parts.push(`COUNT=${Math.trunc(rule.count)}`)
  if (rule.until !== undefined) {
    parts.push(`UNTIL=${allDay === true ? formatDateOnly(rule.until) : formatUtcDateTime(rule.until)}`)
  }
  if (rule.byMonth !== undefined && rule.byMonth.length > 0) {
    parts.push(`BYMONTH=${Arr.join(Arr.map(rule.byMonth, String), ",")}`)
  }
  if (rule.byMonthDay !== undefined && rule.byMonthDay.length > 0) {
    parts.push(`BYMONTHDAY=${Arr.join(Arr.map(rule.byMonthDay, String), ",")}`)
  }
  if (rule.byDay !== undefined && rule.byDay.length > 0) parts.push(`BYDAY=${Arr.join(rule.byDay, ",")}`)
  if (rule.bySetPos !== undefined && rule.bySetPos.length > 0) {
    parts.push(`BYSETPOS=${Arr.join(Arr.map(rule.bySetPos, String), ",")}`)
  }
  if (rule.wkst !== undefined) parts.push(`WKST=${rule.wkst}`)
  return Arr.join(parts, ";")
}

const readText = (component: Component, name: string): string | undefined => {
  const found = getLine(component, name)
  return found === undefined ? undefined : unescapeText(found.value)
}

const toEventNode = (component: Component): EventNode => {
  const dtStartLine = getLine(component, "DTSTART")
  const rrule = getLine(component, "RRULE")?.value
  const recurrenceId = parseDateLine(getLine(component, "RECURRENCE-ID"))
  const tzid = dtStartLine === undefined ? undefined : getParam(dtStartLine, "TZID")[0]
  return {
    _tag: "EventNode",
    uid: getLine(component, "UID")?.value,
    summary: readText(component, "SUMMARY"),
    start: parseDateLine(dtStartLine),
    end: parseDateLine(getLine(component, "DTEND")),
    location: readText(component, "LOCATION"),
    description: readText(component, "DESCRIPTION"),
    status: getLine(component, "STATUS")?.value,
    ...(rrule !== undefined ? { rrule } : {}),
    ...(recurrenceId !== undefined ? { recurrenceId } : {}),
    ...(tzid !== undefined ? { tzid } : {}),
    component
  }
}

const toTodoNode = (component: Component): TodoNode => {
  const prioRaw = getLine(component, "PRIORITY")?.value
  const pctRaw = getLine(component, "PERCENT-COMPLETE")?.value
  return {
    _tag: "TodoNode",
    uid: getLine(component, "UID")?.value,
    summary: readText(component, "SUMMARY"),
    due: parseDateLine(getLine(component, "DUE")),
    start: parseDateLine(getLine(component, "DTSTART")),
    status: getLine(component, "STATUS")?.value,
    priority: prioRaw === undefined ? undefined : Option.getOrUndefined(Num.parse(prioRaw)),
    percentComplete: pctRaw === undefined ? undefined : Option.getOrUndefined(Num.parse(pctRaw)),
    description: readText(component, "DESCRIPTION"),
    component
  }
}

const toJournalNode = (component: Component): JournalNode => ({
  _tag: "JournalNode",
  uid: getLine(component, "UID")?.value,
  summary: readText(component, "SUMMARY"),
  start: parseDateLine(getLine(component, "DTSTART")),
  description: readText(component, "DESCRIPTION"),
  status: getLine(component, "STATUS")?.value,
  component
})

const mailto = (email: string) => Str.startsWith("mailto:")(Str.toLowerCase(email)) ? email : `mailto:${email}`

const renderAlarm = (a: Alarm): Component => {
  const lines: Array<ContentLine> = [
    line("ACTION", a.action),
    line("TRIGGER", a.trigger)
  ]
  if (a.description !== undefined) lines.push(line("DESCRIPTION", escapeText(a.description)))
  if (a.summary !== undefined) lines.push(line("SUMMARY", escapeText(a.summary)))
  return { name: "VALARM", lines, children: [] }
}

const renderDateLine = (name: string, date: DateTime.Utc, allDay?: boolean, tzid?: string): ContentLine => {
  if (allDay === true) return line(name, formatDateOnly(date), [["VALUE", ["DATE"]]])
  if (tzid !== undefined) return line(name, formatLocalDateTime(date, tzid), [["TZID", [tzid]]])
  return line(name, formatUtcDateTime(date))
}

const renderDateListLine = (
  name: string,
  dates: ReadonlyArray<DateTime.Utc>,
  allDay?: boolean,
  tzid?: string
): ContentLine => {
  if (allDay === true) return line(name, Arr.join(Arr.map(dates, formatDateOnly), ","), [["VALUE", ["DATE"]]])
  if (tzid !== undefined) {
    return line(name, Arr.join(Arr.map(dates, (d) => formatLocalDateTime(d, tzid)), ","), [["TZID", [tzid]]])
  }
  return line(name, Arr.join(Arr.map(dates, formatUtcDateTime), ","))
}

const renderEvent = (input: Event): Component => {
  const lines: Array<ContentLine> = [
    line("UID", input.uid),
    line("DTSTAMP", formatUtcDateTime(input.stamp ?? input.start)),
    renderDateLine("DTSTART", input.start, input.allDay, input.tzid)
  ]
  if (input.end !== undefined) {
    lines.push(renderDateLine("DTEND", input.end, input.allDay, input.tzid))
  }
  if (input.recurrenceId !== undefined) {
    lines.push(renderDateLine("RECURRENCE-ID", input.recurrenceId, input.allDay, input.tzid))
  }
  lines.push(line("SUMMARY", escapeText(input.summary)))
  if (input.location !== undefined) lines.push(line("LOCATION", escapeText(input.location)))
  if (input.description !== undefined) lines.push(line("DESCRIPTION", escapeText(input.description)))
  if (input.url !== undefined) lines.push(line("URL", input.url))
  if (input.status !== undefined) lines.push(line("STATUS", input.status))
  if (input.rrule !== undefined) {
    lines.push(line("RRULE", typeof input.rrule === "string" ? input.rrule : formatRRule(input.rrule, input.allDay)))
  }
  if (input.exdates !== undefined && input.exdates.length > 0) {
    lines.push(renderDateListLine("EXDATE", input.exdates, input.allDay, input.tzid))
  }
  if (input.rdates !== undefined && input.rdates.length > 0) {
    lines.push(renderDateListLine("RDATE", input.rdates, input.allDay, input.tzid))
  }
  if (input.organizer !== undefined) {
    const params: ReadonlyArray<readonly [string, ReadonlyArray<string>]> = input.organizer.name === undefined
      ? []
      : [["CN", [input.organizer.name]]]
    lines.push(line("ORGANIZER", mailto(input.organizer.email), params))
  }
  for (const attendee of input.attendees ?? []) {
    const params: Array<readonly [string, ReadonlyArray<string>]> = []
    if (attendee.name !== undefined) params.push(["CN", [attendee.name]])
    if (attendee.role !== undefined) params.push(["ROLE", [attendee.role]])
    if (attendee.status !== undefined) params.push(["PARTSTAT", [attendee.status]])
    if (attendee.rsvp !== undefined) params.push(["RSVP", [attendee.rsvp ? "TRUE" : "FALSE"]])
    lines.push(line("ATTENDEE", mailto(attendee.email), params))
  }
  return { name: "VEVENT", lines, children: Arr.map(input.alarms ?? [], renderAlarm) }
}

const renderTodo = (input: Todo): Component => {
  const stamp = input.stamp ?? input.start ?? input.due ?? DateTime.makeUnsafe("1970-01-01T00:00:00Z")
  const lines: Array<ContentLine> = [
    line("UID", input.uid),
    line("DTSTAMP", formatUtcDateTime(stamp)),
    line("SUMMARY", escapeText(input.summary))
  ]
  if (input.start !== undefined) lines.push(line("DTSTART", formatUtcDateTime(input.start)))
  if (input.due !== undefined) lines.push(line("DUE", formatUtcDateTime(input.due)))
  if (input.status !== undefined) lines.push(line("STATUS", input.status))
  if (input.priority !== undefined) lines.push(line("PRIORITY", String(Math.trunc(input.priority))))
  if (input.percentComplete !== undefined) {
    lines.push(
      line("PERCENT-COMPLETE", String(Num.clamp(Math.trunc(input.percentComplete), { minimum: 0, maximum: 100 })))
    )
  }
  if (input.description !== undefined) lines.push(line("DESCRIPTION", escapeText(input.description)))
  return { name: "VTODO", lines, children: Arr.map(input.alarms ?? [], renderAlarm) }
}

const renderJournal = (input: Journal): Component => {
  const stamp = input.stamp ?? input.start ?? DateTime.makeUnsafe("1970-01-01T00:00:00Z")
  const lines: Array<ContentLine> = [
    line("UID", input.uid),
    line("DTSTAMP", formatUtcDateTime(stamp)),
    line("SUMMARY", escapeText(input.summary))
  ]
  if (input.start !== undefined) lines.push(line("DTSTART", formatUtcDateTime(input.start)))
  if (input.description !== undefined) lines.push(line("DESCRIPTION", escapeText(input.description)))
  if (input.status !== undefined) lines.push(line("STATUS", input.status))
  return { name: "VJOURNAL", lines, children: [] }
}

/**
 * Lists the events (`VEVENT`) in a calendar, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const events = (self: Calendar): ReadonlyArray<EventNode> =>
  Arr.map(Arr.filter(self.component.children, (child) => child.name === "VEVENT"), toEventNode)

/**
 * Lists the to-do items (`VTODO`) in a calendar, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const todos = (self: Calendar): ReadonlyArray<TodoNode> =>
  Arr.map(Arr.filter(self.component.children, (child) => child.name === "VTODO"), toTodoNode)

/**
 * Lists the journal entries (`VJOURNAL`) in a calendar, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const journals = (self: Calendar): ReadonlyArray<JournalNode> =>
  Arr.map(Arr.filter(self.component.children, (child) => child.name === "VJOURNAL"), toJournalNode)

/**
 * Lists the `VALARM` reminders attached to an event or to-do node.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const alarms = (node: EventNode | TodoNode): ReadonlyArray<Alarm> =>
  Arr.map(
    Arr.filter(node.component.children, (c) => c.name === "VALARM"),
    (c): Alarm => {
      const actionRaw = getLine(c, "ACTION")?.value
      const action: Alarm["action"] = actionRaw === "EMAIL" || actionRaw === "AUDIO" ? actionRaw : "DISPLAY"
      return {
        _tag: "Alarm",
        action,
        trigger: getLine(c, "TRIGGER")?.value ?? "",
        ...(readText(c, "DESCRIPTION") !== undefined ? { description: readText(c, "DESCRIPTION") } : {}),
        ...(readText(c, "SUMMARY") !== undefined ? { summary: readText(c, "SUMMARY") } : {})
      }
    }
  )

/**
 * Lists the attendees of an existing event node.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const attendees = (
  node: EventNode
): ReadonlyArray<{ readonly email: string; readonly name: string | undefined }> =>
  Arr.map(getLines(node.component, "ATTENDEE"), (item) => ({
    email: Str.replace(/^mailto:/i, "")(item.value),
    name: getParam(item, "CN")[0]
  }))

/**
 * Lists the attendees of an existing event node including `role`, `status`
 * (`PARTSTAT`), and `rsvp`.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const attendeeDetails = (node: EventNode): ReadonlyArray<Attendee> =>
  Arr.map(getLines(node.component, "ATTENDEE"), (item): Attendee => {
    const name = getParam(item, "CN")[0]
    const roleRaw = getParam(item, "ROLE")[0]
    const statusRaw = getParam(item, "PARTSTAT")[0]
    const rsvpRaw = getParam(item, "RSVP")[0]
    const role = roleRaw === "REQ-PARTICIPANT" || roleRaw === "OPT-PARTICIPANT" || roleRaw === "NON-PARTICIPANT"
      ? roleRaw
      : undefined
    const status = statusRaw === "NEEDS-ACTION" || statusRaw === "ACCEPTED" || statusRaw === "DECLINED" ||
        statusRaw === "TENTATIVE"
      ? statusRaw
      : undefined
    const rsvp = rsvpRaw === undefined ? undefined : Str.toUpperCase(rsvpRaw) === "TRUE"
    return {
      email: Str.replace(/^mailto:/i, "")(item.value),
      ...(name !== undefined ? { name } : {}),
      ...(role !== undefined ? { role } : {}),
      ...(status !== undefined ? { status } : {}),
      ...(rsvp !== undefined ? { rsvp } : {})
    }
  })

/**
 * Reads the organizer (`ORGANIZER`) of an existing event node, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const organizer = (
  node: EventNode
): { readonly email: string; readonly name?: string | undefined } | undefined => {
  const item = getLine(node.component, "ORGANIZER")
  if (item === undefined) return undefined
  const name = getParam(item, "CN")[0]
  return {
    email: Str.replace(/^mailto:/i, "")(item.value),
    ...(name !== undefined ? { name } : {})
  }
}

// -- recurrence expansion (RFC 5545) ----------------------------------------

const weekdayIndex: Readonly<Record<Weekday, number>> = {
  SU: 0,
  MO: 1,
  TU: 2,
  WE: 3,
  TH: 4,
  FR: 5,
  SA: 6
}

const isLeapYear = (year: number): boolean => (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0

const daysInMonth = (year: number, month1: number): number => {
  switch (month1) {
    case 2:
      return isLeapYear(year) ? 29 : 28
    case 4:
    case 6:
    case 9:
    case 11:
      return 30
    default:
      return 31
  }
}

const parseByDaySpec = (spec: string): { readonly ord: number | undefined; readonly day: number } | undefined => {
  const m = /^([+-]?\d+)?(MO|TU|WE|TH|FR|SA|SU)$/.exec(Str.toUpperCase(spec))
  if (m === null) return undefined
  const ord = m[1] === undefined ? undefined : Number(m[1])
  return { ord, day: weekdayIndex[m[2] as Weekday] }
}

const utcParts = (ms: number) => DateTime.toPartsUtc(DateTime.makeUnsafe(ms))

const weekdayOfUtc = (year: number, month1: number, day: number): number | undefined => {
  const ms = makeUtcMs(year, month1, day, 0, 0, 0)
  if (!isValidEpochMs(ms)) return undefined
  return (((Math.floor(ms / 86_400_000) + 4) % 7) + 7) % 7
}

const monthDaysMatchingByDay = (year: number, month1: number, specs: ReadonlyArray<string>): ReadonlyArray<number> => {
  const total = daysInMonth(year, month1)
  const days = new Set<number>()
  for (const spec of specs) {
    const parsed = parseByDaySpec(spec)
    if (parsed === undefined) continue
    const matching: Array<number> = []
    for (let d = 1; d <= total; d++) {
      if (weekdayOfUtc(year, month1, d) === parsed.day) matching.push(d)
    }
    if (parsed.ord === undefined) {
      for (const d of matching) days.add(d)
    } else if (parsed.ord > 0 && parsed.ord <= matching.length) {
      days.add(matching[parsed.ord - 1]!)
    } else if (parsed.ord < 0 && -parsed.ord <= matching.length) {
      days.add(matching[matching.length + parsed.ord]!)
    }
  }
  return Arr.sort(Arr.fromIterable(days), Num.Order)
}

const monthDaysMatchingByMonthDay = (
  year: number,
  month1: number,
  mdays: ReadonlyArray<number>
): ReadonlyArray<number> => {
  const total = daysInMonth(year, month1)
  const inRange = Num.between({ minimum: 1, maximum: total })
  const out = new Set<number>()
  for (const md of mdays) {
    const resolved = md > 0 ? md : total + 1 + md
    if (inRange(resolved)) out.add(resolved)
  }
  return Arr.sort(Arr.fromIterable(out), Num.Order)
}

const localParts = (ms: number, tzid?: string) => {
  const dt = DateTime.makeUnsafe(ms)
  if (tzid !== undefined) {
    const zoned = DateTime.setZoneNamed(dt, tzid)
    if (Option.isSome(zoned)) return DateTime.toParts(zoned.value)
  }
  return DateTime.toPartsUtc(dt)
}

const applyBySetPos = (
  candidates: ReadonlyArray<number>,
  bySetPos: ReadonlyArray<number> | undefined
): ReadonlyArray<number> => {
  if (bySetPos === undefined || bySetPos.length === 0) return candidates
  const n = candidates.length
  const picked = new Set<number>()
  for (const pos of bySetPos) {
    const idx = pos > 0 ? pos - 1 : n + pos
    if (idx >= 0 && idx < n) picked.add(candidates[idx]!)
  }
  return Arr.sort(Arr.fromIterable(picked), Num.Order)
}

const yearDatesMatchingByDay = (
  year: number,
  specs: ReadonlyArray<string>
): ReadonlyArray<readonly [number, number]> => {
  const seen = new Set<number>()
  const out: Array<readonly [number, number]> = []
  const allDays: Array<readonly [number, number, number]> = []
  for (let m1 = 1; m1 <= 12; m1++) {
    const total = daysInMonth(year, m1)
    for (let d = 1; d <= total; d++) {
      const wd = weekdayOfUtc(year, m1, d)
      if (wd !== undefined) allDays.push([m1, d, wd])
    }
  }
  for (const spec of specs) {
    const parsed = parseByDaySpec(spec)
    if (parsed === undefined) continue
    const matching = Arr.filter(allDays, (entry) => entry[2] === parsed.day)
    if (parsed.ord === undefined) {
      for (const [m1, d] of matching) {
        const key = m1 * 100 + d
        if (!seen.has(key)) {
          seen.add(key)
          out.push([m1, d])
        }
      }
    } else {
      const idx = parsed.ord > 0 ? parsed.ord - 1 : matching.length + parsed.ord
      if (idx >= 0 && idx < matching.length) {
        const [m1, d] = matching[idx]!
        const key = m1 * 100 + d
        if (!seen.has(key)) {
          seen.add(key)
          out.push([m1, d])
        }
      }
    }
  }
  return Arr.sortWith(out, ([m1, d]) => m1 * 100 + d, Num.Order)
}

const expandRRuleTimestamps = (
  startMs: number,
  rule: RRule,
  rangeStartMs: number,
  rangeEndMs: number,
  tzid?: string,
  durationMs = 0
): ReadonlyArray<number> => {
  if (rule.count === 0) return []
  const interval = Num.clamp(Math.trunc(rule.interval ?? 1), { minimum: 1, maximum: 100_000_000 })
  const untilMs = rule.until === undefined ? Number.POSITIVE_INFINITY : DateTime.toEpochMillis(rule.until)
  const hardEnd = Math.min(rangeEndMs, untilMs)
  const effectiveRangeStartMs = rangeStartMs - Math.max(0, durationMs)
  const hasCount = rule.count !== undefined
  const maxSafetyOccurrences = 500_000
  const maxStepBudget = 5_000_000
  const maxCount = Math.min(rule.count ?? maxSafetyOccurrences, maxSafetyOccurrences)
  const sp = localParts(startMs, tzid)
  const startY = sp.year
  const startM = sp.month
  const startD = sp.day
  const hh = sp.hour
  const mm = sp.minute
  const ss = sp.second
  const toMs = (y: number, m1: number, d: number): number | undefined =>
    wallClockToUtcMsStrict(y, m1, d, hh, mm, ss, tzid)
  const results: Array<number> = []

  const pushCandidate = (ms: number): boolean => {
    if (ms < startMs) return true
    if (ms > hardEnd) return false
    if (!hasCount && ms < effectiveRangeStartMs - 86_400_000) return true
    results.push(ms)
    return results.length < maxCount
  }

  const byDayNums = rule.byDay === undefined
    ? undefined
    : Arr.flatMap(rule.byDay, (s) => {
      const p = parseByDaySpec(s)
      return p === undefined ? [] : [p.day]
    })

  const spanDays = Number.isFinite(hardEnd)
    ? Math.max(0, Math.ceil((hardEnd - Math.min(startMs, effectiveRangeStartMs)) / 86_400_000))
    : 50_000
  const maxSteps = hasCount
    ? Num.clamp(Math.max(50_000, spanDays + 366, maxCount * 10), { minimum: 50_000, maximum: maxStepBudget })
    : Num.clamp(spanDays + 366, { minimum: 50_000, maximum: maxSafetyOccurrences })
  if (rule.freq === "DAILY") {
    const startWallUtc = makeUtcMs(startY, startM, startD, 0, 0, 0)
    const stepMs = interval * 86_400_000
    let startStep = 0
    if (!hasCount && effectiveRangeStartMs > startMs + stepMs) {
      startStep = Math.max(0, Math.floor((effectiveRangeStartMs - startMs) / stepMs) - 2)
    }
    for (let step = 0; step < maxSteps && results.length < maxCount; step++) {
      const candWallMs = startWallUtc + (startStep + step) * stepMs
      if (!isValidEpochMs(candWallMs) || candWallMs > hardEnd + 86_400_000) break
      const d = utcParts(candWallMs)
      const ms = toMs(d.year, d.month, d.day)
      if (ms === undefined) continue
      if (ms > hardEnd) break
      const okMonth = rule.byMonth === undefined || Arr.contains(rule.byMonth, d.month)
      const okMday = rule.byMonthDay === undefined ||
        Arr.contains(monthDaysMatchingByMonthDay(d.year, d.month, rule.byMonthDay), d.day)
      const okDay = byDayNums === undefined || Arr.contains(byDayNums, d.weekDay)
      if (okMonth && okMday && okDay) {
        if (!pushCandidate(ms)) break
      }
    }
  } else if (rule.freq === "WEEKLY") {
    const wkstNum = weekdayIndex[rule.wkst ?? "MO"]
    const startDow = sp.weekDay
    const offsetToWeekStart = (startDow - wkstNum + 7) % 7
    const week0WallUtc = makeUtcMs(startY, startM, startD, 0, 0, 0) - offsetToWeekStart * 86_400_000
    const targetDays = byDayNums !== undefined && byDayNums.length > 0 ? byDayNums : [startDow]
    const orderedOffsets = Arr.filter(
      Arr.makeBy(7, (i) => i),
      (offset) => Arr.contains(targetDays, (wkstNum + offset) % 7)
    )
    const weekStepMs = interval * 7 * 86_400_000
    let startWeek = 0
    if (!hasCount && effectiveRangeStartMs > startMs + weekStepMs) {
      startWeek = Math.max(0, Math.floor((effectiveRangeStartMs - startMs) / weekStepMs) - 2)
    }
    for (let w = 0; w < maxSteps && results.length < maxCount; w++) {
      const weekBase = week0WallUtc + (startWeek + w) * weekStepMs
      if (!isValidEpochMs(weekBase) || weekBase > hardEnd + 7 * 86_400_000) break
      const periodCandidates: Array<number> = []
      for (const offset of orderedOffsets) {
        const dayMs = weekBase + offset * 86_400_000
        if (!isValidEpochMs(dayMs)) continue
        const d = utcParts(dayMs)
        if (rule.byMonth !== undefined && !Arr.contains(rule.byMonth, d.month)) continue
        const ms = toMs(d.year, d.month, d.day)
        if (ms !== undefined) periodCandidates.push(ms)
      }
      const filtered = applyBySetPos(periodCandidates, rule.bySetPos)
      let stop = false
      for (const ms of filtered) {
        if (ms < startMs) continue
        if (!pushCandidate(ms)) {
          stop = true
          break
        }
      }
      if (stop) break
    }
  } else if (rule.freq === "MONTHLY") {
    const startTotalMonths = startY * 12 + (startM - 1)
    let startStep = 0
    if (!hasCount && effectiveRangeStartMs > startMs) {
      const rp = localParts(effectiveRangeStartMs, tzid)
      const rangeTotalMonths = rp.year * 12 + (rp.month - 1)
      startStep = Math.max(0, Math.floor((rangeTotalMonths - startTotalMonths) / interval) - 1)
    }
    for (let step = 0; step < maxSteps && results.length < maxCount; step++) {
      const totalMonths = startTotalMonths + (startStep + step) * interval
      const y = Math.floor(totalMonths / 12)
      const m1 = (totalMonths % 12) + 1
      const monthStartMs = makeUtcMs(y, m1, 1, 0, 0, 0)
      if (!isValidEpochMs(monthStartMs) || monthStartMs > hardEnd + 86_400_000) break
      if (rule.byMonth !== undefined && !Arr.contains(rule.byMonth, m1)) continue
      let candidateDays: ReadonlyArray<number>
      if (rule.byDay !== undefined && rule.byDay.length > 0) {
        candidateDays = monthDaysMatchingByDay(y, m1, rule.byDay)
        if (rule.byMonthDay !== undefined) {
          const allowed = monthDaysMatchingByMonthDay(y, m1, rule.byMonthDay)
          candidateDays = Arr.filter(candidateDays, (d) => Arr.contains(allowed, d))
        }
      } else if (rule.byMonthDay !== undefined && rule.byMonthDay.length > 0) {
        candidateDays = monthDaysMatchingByMonthDay(y, m1, rule.byMonthDay)
      } else {
        candidateDays = startD <= daysInMonth(y, m1) ? [startD] : []
      }
      const periodCandidates = applyBySetPos(
        Arr.flatMap(candidateDays, (d) => {
          const ms = toMs(y, m1, d)
          return ms === undefined ? [] : [ms]
        }),
        rule.bySetPos
      )
      let stop = false
      for (const ms of periodCandidates) {
        if (ms < startMs) continue
        if (!pushCandidate(ms)) {
          stop = true
          break
        }
      }
      if (stop) break
    }
  } else {
    // YEARLY
    let startStep = 0
    if (!hasCount && effectiveRangeStartMs > startMs) {
      const rp = localParts(effectiveRangeStartMs, tzid)
      startStep = Math.max(0, Math.floor((rp.year - startY) / interval) - 1)
    }
    for (let step = 0; step < maxSteps && results.length < maxCount; step++) {
      const y = startY + (startStep + step) * interval
      const yearStartMs = makeUtcMs(y, 1, 1, 0, 0, 0)
      if (!isValidEpochMs(yearStartMs) || yearStartMs > hardEnd + 86_400_000) break
      const periodCandidates: Array<number> = []
      if (
        (rule.byMonth === undefined || rule.byMonth.length === 0) &&
        rule.byDay !== undefined &&
        rule.byDay.length > 0
      ) {
        const byMonthDay = rule.byMonthDay
        const allowedByMonth = new Map<number, ReadonlyArray<number>>()
        for (const [m1, d] of yearDatesMatchingByDay(y, rule.byDay)) {
          if (byMonthDay !== undefined && byMonthDay.length > 0) {
            let allowed = allowedByMonth.get(m1)
            if (allowed === undefined) {
              allowed = monthDaysMatchingByMonthDay(y, m1, byMonthDay)
              allowedByMonth.set(m1, allowed)
            }
            if (!Arr.contains(allowed, d)) continue
          }
          const ms = toMs(y, m1, d)
          if (ms !== undefined) periodCandidates.push(ms)
        }
      } else {
        const months = rule.byMonth !== undefined && rule.byMonth.length > 0
          ? Arr.sort(Arr.dedupe(rule.byMonth), Num.Order)
          : rule.byMonthDay !== undefined && rule.byMonthDay.length > 0
          ? Arr.makeBy(12, Num.increment)
          : [startM]
        for (const m1 of months) {
          let candidateDays: ReadonlyArray<number>
          if (rule.byDay !== undefined && rule.byDay.length > 0) {
            candidateDays = monthDaysMatchingByDay(y, m1, rule.byDay)
            if (rule.byMonthDay !== undefined) {
              const allowed = monthDaysMatchingByMonthDay(y, m1, rule.byMonthDay)
              candidateDays = Arr.filter(candidateDays, (d) => Arr.contains(allowed, d))
            }
          } else if (rule.byMonthDay !== undefined && rule.byMonthDay.length > 0) {
            candidateDays = monthDaysMatchingByMonthDay(y, m1, rule.byMonthDay)
          } else {
            candidateDays = startD <= daysInMonth(y, m1) ? [startD] : []
          }
          for (const d of candidateDays) {
            const ms = toMs(y, m1, d)
            if (ms !== undefined) periodCandidates.push(ms)
          }
        }
      }
      const filtered = applyBySetPos(Arr.sort(periodCandidates, Num.Order), rule.bySetPos)
      let stop = false
      for (const ms of filtered) {
        if (ms < startMs) continue
        if (!pushCandidate(ms)) {
          stop = true
          break
        }
      }
      if (stop) break
    }
  }
  return results
}

const readDateList = (component: Component, name: string): ReadonlyArray<number> =>
  Arr.flatMap(getLines(component, name), (item) => {
    const tzid = getParam(item, "TZID")[0]
    return Arr.flatMap(Str.split(",")(item.value), (tok) => {
      const parsed = parseIcalDate(Str.trim(tok), tzid)
      return parsed === undefined ? [] : [DateTime.toEpochMillis(parsed)]
    })
  })

type EventDuration =
  | { readonly kind: "exact"; readonly ms: number }
  | { readonly kind: "nominal"; readonly days: number; readonly timeMs: number }

const parseIcalDuration = (raw: string | undefined): EventDuration | undefined => {
  if (raw === undefined) return undefined
  const m = /^([+-]?)P(?:(\d+)W|(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?)$/i.exec(Str.trim(raw))
  if (m === null) return undefined
  const [, sign, weeks, days, hours, mins, secs] = m
  if (weeks === undefined && days === undefined && hours === undefined && mins === undefined && secs === undefined) {
    return undefined
  }
  if (sign === "-") return { kind: "exact", ms: 0 }
  const nominalDays = (weeks !== undefined ? Number(weeks) * 7 : 0) + (days !== undefined ? Number(days) : 0)
  const timeMs = (
    (hours !== undefined ? Number(hours) * 3_600 : 0) +
    (mins !== undefined ? Number(mins) * 60 : 0) +
    (secs !== undefined ? Number(secs) : 0)
  ) * 1_000
  return nominalDays > 0
    ? { kind: "nominal", days: nominalDays, timeMs }
    : { kind: "exact", ms: timeMs }
}

const resolveEventDuration = (ev: EventNode): EventDuration | undefined => {
  if (ev.start === undefined) return undefined
  if (ev.end !== undefined) {
    return { kind: "exact", ms: Math.max(0, DateTime.toEpochMillis(ev.end) - DateTime.toEpochMillis(ev.start)) }
  }
  const dur = parseIcalDuration(getLine(ev.component, "DURATION")?.value)
  if (dur !== undefined) return dur
  const dtStartLine = getLine(ev.component, "DTSTART")
  if (dtStartLine !== undefined) {
    const valParam = getParam(dtStartLine, "VALUE")[0]
    if (
      (valParam !== undefined && Str.toUpperCase(valParam) === "DATE") ||
      /^\d{8}$/.test(Str.trim(dtStartLine.value))
    ) {
      return { kind: "nominal", days: 1, timeMs: 0 }
    }
  }
  return undefined
}

const durationUpperBoundMs = (dur: EventDuration | undefined): number => {
  if (dur === undefined) return 0
  if (dur.kind === "exact") return Math.max(0, dur.ms)
  return dur.days * 86_400_000 + dur.timeMs + (dur.days > 0 ? 86_400_000 : 0)
}

const computeEndMs = (occStartMs: number, dur: EventDuration | undefined, tzid?: string): number | undefined => {
  if (dur === undefined) return undefined
  if (dur.kind === "exact") return occStartMs + dur.ms
  if (tzid === undefined || dur.days === 0 || !isValidEpochMs(occStartMs)) {
    return occStartMs + dur.days * 86_400_000 + dur.timeMs
  }
  const p = localParts(occStartMs, tzid)
  const wallUtcMs = makeUtcMs(p.year, p.month, p.day + dur.days, p.hour, p.minute, p.second)
  if (Number.isNaN(wallUtcMs)) return Number.POSITIVE_INFINITY
  const zoned = DateTime.makeZoned(wallUtcMs, { timeZone: tzid, adjustForTimeZone: true })
  const baseMs = Option.isSome(zoned) ? DateTime.toEpochMillis(zoned.value) : wallUtcMs
  return Math.max(occStartMs, baseMs + dur.timeMs)
}

const safeDateTime = (ms: number): DateTime.Utc | undefined => isValidEpochMs(ms) ? DateTime.makeUnsafe(ms) : undefined

const overlapsRange = (
  occStartMs: number,
  occEndMs: number | undefined,
  rangeStartMs: number,
  rangeEndMs: number
): boolean =>
  occEndMs !== undefined && occEndMs > occStartMs
    ? occEndMs > rangeStartMs && occStartMs <= rangeEndMs
    : Num.between(occStartMs, { minimum: rangeStartMs, maximum: rangeEndMs })

/**
 * Expands all `VEVENT`s (including `RRULE`, `RDATE`, `EXDATE`, `DURATION`,
 * implicit 1-day `DATE` events, and `RECURRENCE-ID` overrides) within the
 * `[start, end]` window, sorted chronologically. Uses RFC 5545 exclusive `DTEND`
 * overlap for positive-duration events. Recurrence rules are capped at a safety
 * ceiling of 500,000 occurrences per event.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const expand: {
  (start: DateTime.Utc, end: DateTime.Utc): (self: Calendar) => ReadonlyArray<Occurrence>
  (self: Calendar, start: DateTime.Utc, end: DateTime.Utc): ReadonlyArray<Occurrence>
} = dual(3, (self: Calendar, start: DateTime.Utc, end: DateTime.Utc): ReadonlyArray<Occurrence> => {
  const rangeStartMs = DateTime.toEpochMillis(start)
  const rangeEndMs = DateTime.toEpochMillis(end)
  const allEvents = events(self)
  const overrides = new Map<string, Map<number, EventNode>>()
  const masterMetaByUid = new Map<string, { readonly duration: EventDuration; readonly tzid?: string | undefined }>()
  for (const ev of allEvents) {
    if (ev.uid === undefined) continue
    if (ev.recurrenceId !== undefined) {
      let byRec = overrides.get(ev.uid)
      if (byRec === undefined) {
        byRec = new Map<number, EventNode>()
        overrides.set(ev.uid, byRec)
      }
      byRec.set(DateTime.toEpochMillis(ev.recurrenceId), ev)
    } else {
      const dur = resolveEventDuration(ev)
      if (dur !== undefined) masterMetaByUid.set(ev.uid, { duration: dur, tzid: ev.tzid })
    }
  }
  const occurrences: Array<Occurrence> = []
  const emittedOverrides = new Set<EventNode>()
  for (const ev of allEvents) {
    if (ev.recurrenceId !== undefined) continue
    if (ev.start === undefined) continue
    const startMs = DateTime.toEpochMillis(ev.start)
    const duration = resolveEventDuration(ev)
    const exdates = new Set(readDateList(ev.component, "EXDATE"))
    const rdates = readDateList(ev.component, "RDATE")
    const rule = ev.rrule === undefined ? undefined : parseRRule(ev.rrule)
    const timestamps = new Set<number>(
      rule !== undefined
        ? expandRRuleTimestamps(startMs, rule, rangeStartMs, rangeEndMs, ev.tzid, durationUpperBoundMs(duration))
        : [startMs]
    )
    for (const r of rdates) timestamps.add(r)
    const isRecurring = rule !== undefined || rdates.length > 0
    const uidOverrides = ev.uid === undefined ? undefined : overrides.get(ev.uid)
    for (const ts of Arr.sort(Arr.fromIterable(timestamps), Num.Order)) {
      if (exdates.has(ts)) continue
      const override = uidOverrides?.get(ts)
      if (override !== undefined) {
        emittedOverrides.add(override)
        if (override.start === undefined) continue
        const ovStartMs = DateTime.toEpochMillis(override.start)
        const ovDur = resolveEventDuration(override) ?? duration
        const ovEndMs = computeEndMs(ovStartMs, ovDur, override.tzid ?? ev.tzid)
        if (overlapsRange(ovStartMs, ovEndMs, rangeStartMs, rangeEndMs)) {
          occurrences.push({
            uid: override.uid,
            summary: override.summary,
            start: override.start,
            end: override.end ?? (ovEndMs === undefined ? undefined : safeDateTime(ovEndMs)),
            location: override.location,
            description: override.description,
            status: override.status,
            recurring: true,
            event: override
          })
        }
        continue
      }
      const occEndMs = computeEndMs(ts, duration, ev.tzid)
      if (overlapsRange(ts, occEndMs, rangeStartMs, rangeEndMs)) {
        const startDt = safeDateTime(ts)
        if (startDt === undefined) continue
        occurrences.push({
          uid: ev.uid,
          summary: ev.summary,
          start: startDt,
          end: occEndMs === undefined ? undefined : safeDateTime(occEndMs),
          location: ev.location,
          description: ev.description,
          status: ev.status,
          recurring: isRecurring,
          event: ev
        })
      }
    }
  }
  // Include any standalone RECURRENCE-ID overrides whose master wasn't matched in range
  for (const ev of allEvents) {
    if (ev.recurrenceId === undefined || emittedOverrides.has(ev) || ev.start === undefined) continue
    const ovStartMs = DateTime.toEpochMillis(ev.start)
    const masterMeta = ev.uid === undefined ? undefined : masterMetaByUid.get(ev.uid)
    const ovDur = resolveEventDuration(ev) ?? masterMeta?.duration
    const ovEndMs = computeEndMs(ovStartMs, ovDur, ev.tzid ?? masterMeta?.tzid)
    if (overlapsRange(ovStartMs, ovEndMs, rangeStartMs, rangeEndMs)) {
      occurrences.push({
        uid: ev.uid,
        summary: ev.summary,
        start: ev.start,
        end: ev.end ?? (ovEndMs === undefined ? undefined : safeDateTime(ovEndMs)),
        location: ev.location,
        description: ev.description,
        status: ev.status,
        recurring: true,
        event: ev
      })
    }
  }
  return Arr.sortWith(occurrences, (o) => o.start, DateTime.Order)
})

/**
 * Any calendar component accepted by `Ical.append`: an event, to-do, or journal
 * entry (new or decoded node).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type CalendarItem = Event | EventNode | Todo | TodoNode | Journal | JournalNode

const renderCalendarItem = (item: CalendarItem): Component => {
  switch (item._tag) {
    case "EventNode":
    case "TodoNode":
    case "JournalNode":
      return item.component
    case "Event":
      return renderEvent(item)
    case "Todo":
      return renderTodo(item)
    case "Journal":
      return renderJournal(item)
  }
}

/**
 * Adds events, to-dos (`VTODO`), or journal entries (`VJOURNAL`) at the end of
 * a calendar.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (items: ReadonlyArray<CalendarItem>): (self: Calendar) => Calendar
  (self: Calendar, items: ReadonlyArray<CalendarItem>): Calendar
} = dual(2, (self: Calendar, items: ReadonlyArray<CalendarItem>): Calendar =>
  make({
    ...self.component,
    children: [
      ...self.component.children,
      ...Arr.map(items, renderCalendarItem)
    ]
  }))

/**
 * Replaces each `VEVENT` with the events returned by `f`, keeping non-event
 * components (such as `VTIMEZONE`) untouched.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (node: EventNode) => ReadonlyArray<Event | EventNode>): (self: Calendar) => Calendar
  (self: Calendar, f: (node: EventNode) => ReadonlyArray<Event | EventNode>): Calendar
} = dual(2, (self: Calendar, f: (node: EventNode) => ReadonlyArray<Event | EventNode>): Calendar =>
  make({
    ...self.component,
    children: Arr.flatMap(self.component.children, (child) =>
      child.name !== "VEVENT"
        ? [child]
        : Arr.map(f(toEventNode(child)), (item) => item._tag === "EventNode" ? item.component : renderEvent(item)))
  }))

/**
 * Reads an iCalendar string.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString: (text: string) => Effect.Effect<Calendar, OfficeError> = Effect.fn(
  "Ical.decodeString"
)(
  function*(text: string) {
    const components = yield* Effect.fromResult(parseComponents(text))
    const calendar = Arr.filter(components, (item) => item.name === "VCALENDAR")[0]
    if (calendar === undefined) {
      return yield* OfficeError.make({ reason: Unsupported.make({ message: "Input does not contain a VCALENDAR" }) })
    }
    return make(calendar)
  }
)

/**
 * Reads an iCalendar file from UTF-8 bytes.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Calendar, OfficeError> = (bytes) =>
  decodeString(utf8Decode(bytes))

/**
 * Serializes a calendar to RFC 5545 text with CRLF line endings and 75-octet folding.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (self: Calendar): string => formatComponents([self.component])

/**
 * Serializes a calendar to UTF-8 bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Calendar): Effect.Effect<Uint8Array> =>
  Effect.sync(() => self.pipe(encodeString, utf8Encode))

/**
 * Any decoded top-level calendar component yielded by {@link decodeStream} and
 * {@link decodeChannel}: an event, to-do, or journal node.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export type CalendarNode = EventNode | TodoNode | JournalNode

/**
 * Header options for {@link encodeStream} and {@link encodeChannel}.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface StreamCalendarOptions {
  readonly prodId?: string | undefined
  readonly name?: string | undefined
  readonly method?: string | undefined
}

const decodeOneCalendarNode = (lines: ReadonlyArray<string>): Effect.Effect<CalendarNode, OfficeError> =>
  Effect.fromResult(parseUnfoldedComponents(lines)).pipe(
    Effect.flatMap((components): Effect.Effect<CalendarNode, OfficeError> => {
      const comp = components[0]
      if (comp === undefined) {
        return Effect.fail(
          OfficeError.make({ reason: Unsupported.make({ message: "Empty iCalendar component in stream" }) })
        )
      }
      if (comp.name === "VEVENT") return Effect.succeed(toEventNode(comp))
      if (comp.name === "VTODO") return Effect.succeed(toTodoNode(comp))
      if (comp.name === "VJOURNAL") return Effect.succeed(toJournalNode(comp))
      return Effect.fail(
        OfficeError.make({ reason: Unsupported.make({ message: `Unexpected component ${comp.name}` }) })
      )
    })
  )

const isStreamedCalendarComponent = (name: string): boolean =>
  name === "VEVENT" || name === "VTODO" || name === "VJOURNAL"

/**
 * Incrementally decodes a UTF-8 `.ics` byte stream into `VEVENT`, `VTODO`, and
 * `VJOURNAL` nodes with O(1) memory per component.
 *
 * **Details**
 *
 * Handles arbitrary chunk boundaries in linear time, CRLF/LF/CR line endings,
 * RFC 5545 folded continuations (including folded component markers), and
 * nested `VALARM` / `VTIMEZONE` blocks, emitting each `EventNode`, `TodoNode`,
 * or `JournalNode` immediately when its `END:` line arrives.
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const decodeStream = <E = never, R = never>(
  bytes: Stream.Stream<Uint8Array, E, R>
): Stream.Stream<CalendarNode, OfficeError | E, R> =>
  Stream.suspend(() => {
    let sawAnyLine = false
    let sawCalendar = false
    const compStack: Array<string> = []
    let itemLines: Array<string> = []
    let itemChars = 0

    const body = streamLogicalLines(bytes, (line) => {
      const upper = Str.toUpperCase(Str.trim(line))
      return upper === "END:VEVENT" || upper === "END:VTODO" || upper === "END:VJOURNAL" || upper === "END:VCALENDAR"
    }).pipe(
      Stream.mapEffect((logicalLine): Effect.Effect<Option.Option<CalendarNode>, OfficeError> => {
        const trimmed = Str.trim(logicalLine)
        if (trimmed.length === 0) return Effect.succeedNone
        sawAnyLine = true
        const upper = Str.toUpperCase(trimmed)

        if (Str.startsWith("BEGIN:")(upper)) {
          const name = Str.trim(Str.slice(6)(upper))
          if (compStack.length === 0) {
            if (name !== "VCALENDAR") {
              return Effect.fail(
                OfficeError.make({
                  reason: Unsupported.make({ message: `Expected BEGIN:VCALENDAR, got ${logicalLine}` })
                })
              )
            }
            sawCalendar = true
            compStack.push("VCALENDAR")
            return Effect.succeedNone
          }
          if (compStack.length >= maxStreamNestingDepth) {
            return Effect.fail(
              OfficeError.make({
                reason: Unsupported.make({
                  message: `Streamed iCalendar exceeds maximum nesting depth (${maxStreamNestingDepth})`
                })
              })
            )
          }
          if (compStack.length === 1 && compStack[0] === "VCALENDAR" && isStreamedCalendarComponent(name)) {
            itemLines = [logicalLine]
            itemChars = logicalLine.length
          } else if (itemLines.length > 0) {
            itemChars += logicalLine.length
            if (itemChars > maxStreamComponentChars) {
              return Effect.fail(
                OfficeError.make({
                  reason: Unsupported.make({
                    message: `Streamed iCalendar component exceeds maximum size (${maxStreamComponentChars} chars)`
                  })
                })
              )
            }
            itemLines.push(logicalLine)
          }
          compStack.push(name)
          return Effect.succeedNone
        }

        if (Str.startsWith("END:")(upper)) {
          const name = Str.trim(Str.slice(4)(upper))
          const top = compStack.pop()
          if (top !== name) {
            return Effect.fail(
              OfficeError.make({
                reason: Unsupported.make({
                  message: `Mismatched END:${name} (expected ${top === undefined ? "none" : `END:${top}`})`
                })
              })
            )
          }
          if (itemLines.length > 0) {
            itemChars += logicalLine.length
            if (itemChars > maxStreamComponentChars) {
              return Effect.fail(
                OfficeError.make({
                  reason: Unsupported.make({
                    message: `Streamed iCalendar component exceeds maximum size (${maxStreamComponentChars} chars)`
                  })
                })
              )
            }
            itemLines.push(logicalLine)
            if (compStack.length === 1 && compStack[0] === "VCALENDAR") {
              const completed = itemLines
              itemLines = []
              itemChars = 0
              return decodeOneCalendarNode(completed).pipe(Effect.asSome)
            }
          }
          return Effect.succeedNone
        }

        if (compStack.length === 0) {
          return Effect.fail(
            OfficeError.make({
              reason: Unsupported.make({ message: `Unexpected iCalendar line outside VCALENDAR: ${logicalLine}` })
            })
          )
        }
        if (itemLines.length > 0) {
          itemChars += logicalLine.length
          if (itemChars > maxStreamComponentChars) {
            return Effect.fail(
              OfficeError.make({
                reason: Unsupported.make({
                  message: `Streamed iCalendar component exceeds maximum size (${maxStreamComponentChars} chars)`
                })
              })
            )
          }
          itemLines.push(logicalLine)
        }
        return Effect.succeedNone
      }),
      Stream.filterMap((opt) => Option.isSome(opt) ? Result.succeed(opt.value) : Result.failVoid)
    )

    const tail = Stream.fromEffect(
      Effect.suspend(() => {
        if (compStack.length > 0) {
          return Effect.fail(
            OfficeError.make({
              reason: Unsupported.make({
                message: `Unclosed ${compStack[compStack.length - 1]!} in iCalendar stream`
              })
            })
          )
        }
        if (sawAnyLine && !sawCalendar) {
          return Effect.fail(
            OfficeError.make({ reason: Unsupported.make({ message: "Input does not contain a VCALENDAR" }) })
          )
        }
        return Effect.void
      })
    ).pipe(Stream.drain)

    return Stream.concat(body, tail)
  })

/**
 * Incrementally serializes a stream of `CalendarItem` values (`Event`, `Todo`,
 * `Journal`, or decoded nodes) into a UTF-8 `.ics` `VCALENDAR` byte stream with
 * O(1) memory per item.
 *
 * @stability experimental
 * @category encoding
 * @since 0.3.0
 */
export const encodeStream = <E = never, R = never>(
  items: Stream.Stream<CalendarItem, E, R>,
  options?: StreamCalendarOptions
): Stream.Stream<Uint8Array, E, R> => {
  const headerComp: Component = {
    name: "VCALENDAR",
    lines: [
      line("VERSION", "2.0"),
      line("PRODID", options?.prodId ?? "-//effect-office//EN"),
      line("CALSCALE", "GREGORIAN"),
      ...(options?.method === undefined ? [] : [line("METHOD", options.method)]),
      ...(options?.name === undefined ? [] : [line("X-WR-CALNAME", escapeText(options.name))])
    ],
    children: []
  }
  const fullShell = formatComponents([headerComp])
  const endMarker = "END:VCALENDAR\r\n"
  const headerBytes = utf8Encode(
    Str.endsWith(endMarker)(fullShell) ? Str.slice(0, fullShell.length - endMarker.length)(fullShell) : fullShell
  )
  const footerBytes = utf8Encode(endMarker)
  return Stream.concat(
    Stream.make(headerBytes),
    Stream.concat(
      items.pipe(Stream.map((item) => utf8Encode(formatComponents([renderCalendarItem(item)])))),
      Stream.make(footerBytes)
    )
  )
}

/**
 * Creates a `Channel` that incrementally decodes UTF-8 `.ics` byte chunks into
 * `CalendarNode` values for use with `Stream.pipeThroughChannel`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const decodeChannel = <IE = never>(): Channel.Channel<
  Arr.NonEmptyReadonlyArray<CalendarNode>,
  IE | OfficeError,
  void,
  Arr.NonEmptyReadonlyArray<Uint8Array>,
  IE,
  unknown
> =>
  Channel.fromTransform((upstream, scope) =>
    upstream.pipe(
      Pull.catchDone(() => Cause.done()),
      Effect.succeed,
      Stream.fromPull,
      (s) => decodeStream(s),
      Stream.toChannel,
      (ch) => Channel.toPullScoped(ch, scope)
    )
  )

/**
 * Creates a `Channel` that incrementally encodes `CalendarItem` values into
 * UTF-8 `.ics` byte chunks for use with `Stream.pipeThroughChannel`.
 *
 * @stability experimental
 * @category encoding
 * @since 0.3.0
 */
export const encodeChannel = <IE = never>(
  options?: StreamCalendarOptions
): Channel.Channel<
  Arr.NonEmptyReadonlyArray<Uint8Array>,
  IE,
  void,
  Arr.NonEmptyReadonlyArray<CalendarItem>,
  IE,
  unknown
> =>
  Channel.fromTransform((upstream, scope) =>
    upstream.pipe(
      Pull.catchDone(() => Cause.done()),
      Effect.succeed,
      Stream.fromPull,
      (s) => encodeStream(s, options),
      Stream.toChannel,
      (ch) => Channel.toPullScoped(ch, scope)
    )
  )
