/**
 * Create and edit iCalendar (`.ics`) files (RFC 5545).
 *
 * A `Calendar` is an immutable value and every edit returns a new one. New events
 * are described as plain data, while events already in a calendar come back as
 * `EventNode` values that keep their original properties and alarms untouched.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import { dual } from "effect/Function"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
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
  parseComponents,
  unescapeText
} from "./internal/contentLines.ts"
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
  readonly location?: string | undefined
  readonly description?: string | undefined
  readonly url?: string | undefined
  readonly organizer?: { readonly email: string; readonly name?: string | undefined } | undefined
  readonly attendees?: ReadonlyArray<Attendee> | undefined
  readonly status?: "TENTATIVE" | "CONFIRMED" | "CANCELLED" | undefined
  readonly rrule?: string | undefined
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
  readonly component: Component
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

const pad2 = (n: number) => Str.padStart(2, "0")(String(n))
const pad4 = (n: number) => Str.padStart(4, "0")(String(n))

const formatUtcDateTime = (date: DateTime.Utc): string => {
  const parts = DateTime.toPartsUtc(date)
  return `${pad4(parts.year)}${pad2(parts.month)}${pad2(parts.day)}T${pad2(parts.hour)}${pad2(parts.minute)}${
    pad2(parts.second)
  }Z`
}

const formatDateOnly = (date: DateTime.Utc): string => {
  const parts = DateTime.toPartsUtc(date)
  return `${pad4(parts.year)}${pad2(parts.month)}${pad2(parts.day)}`
}

const parseIcalDate = (raw: string | undefined): DateTime.Utc | undefined => {
  if (raw === undefined) return undefined
  const dateTime = /^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})(Z?)$/.exec(raw)
  if (dateTime !== null) {
    const [, y, m, d, hh, mm, ss] = dateTime
    return Option.getOrUndefined(DateTime.make(`${y}-${m}-${d}T${hh}:${mm}:${ss}Z`))
  }
  const dateOnly = /^(\d{4})(\d{2})(\d{2})$/.exec(raw)
  if (dateOnly !== null) {
    const [, y, m, d] = dateOnly
    return Option.getOrUndefined(DateTime.make(`${y}-${m}-${d}T00:00:00Z`))
  }
  return undefined
}

const readText = (component: Component, name: string): string | undefined => {
  const found = getLine(component, name)
  return found === undefined ? undefined : unescapeText(found.value)
}

const toEventNode = (component: Component): EventNode => ({
  _tag: "EventNode",
  uid: getLine(component, "UID")?.value,
  summary: readText(component, "SUMMARY"),
  start: parseIcalDate(getLine(component, "DTSTART")?.value),
  end: parseIcalDate(getLine(component, "DTEND")?.value),
  location: readText(component, "LOCATION"),
  description: readText(component, "DESCRIPTION"),
  status: getLine(component, "STATUS")?.value,
  component
})

const mailto = (email: string) => Str.startsWith("mailto:")(Str.toLowerCase(email)) ? email : `mailto:${email}`

const renderEvent = (input: Event): Component => {
  const lines: Array<ContentLine> = [
    line("UID", input.uid),
    line("DTSTAMP", formatUtcDateTime(input.stamp ?? input.start)),
    input.allDay === true
      ? line("DTSTART", formatDateOnly(input.start), [["VALUE", ["DATE"]]])
      : line("DTSTART", formatUtcDateTime(input.start))
  ]
  if (input.end !== undefined) {
    lines.push(
      input.allDay === true
        ? line("DTEND", formatDateOnly(input.end), [["VALUE", ["DATE"]]])
        : line("DTEND", formatUtcDateTime(input.end))
    )
  }
  lines.push(line("SUMMARY", escapeText(input.summary)))
  if (input.location !== undefined) lines.push(line("LOCATION", escapeText(input.location)))
  if (input.description !== undefined) lines.push(line("DESCRIPTION", escapeText(input.description)))
  if (input.url !== undefined) lines.push(line("URL", input.url))
  if (input.status !== undefined) lines.push(line("STATUS", input.status))
  if (input.rrule !== undefined) lines.push(line("RRULE", input.rrule))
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
    lines.push(line("ATTENDEE", mailto(attendee.email), params))
  }
  return { name: "VEVENT", lines, children: [] }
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
 * Adds events at the end of a calendar.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (items: ReadonlyArray<Event | EventNode>): (self: Calendar) => Calendar
  (self: Calendar, items: ReadonlyArray<Event | EventNode>): Calendar
} = dual(2, (self: Calendar, items: ReadonlyArray<Event | EventNode>): Calendar =>
  make({
    ...self.component,
    children: [
      ...self.component.children,
      ...Arr.map(items, (item) => item._tag === "EventNode" ? item.component : renderEvent(item))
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

const utf8Decode = new TextDecoder()
const utf8Encode = new TextEncoder()

/**
 * Reads an iCalendar string.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString: (text: string) => Effect.Effect<Calendar, OfficeError> = Effect.fn("Ical.decodeString")(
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
  decodeString(utf8Decode.decode(bytes))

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
  Effect.sync(() => utf8Encode.encode(encodeString(self)))
