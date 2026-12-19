/**
 * Create and edit vCard (`.vcf`) contact files (RFC 6350).
 *
 * An `AddressBook` is an immutable value holding one or more `VCARD` entries.
 * Existing cards come back as `ContactNode` values that keep their original
 * properties (such as `PHOTO`, `ADR`, and `X-*` fields) untouched.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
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
import { utf8Decode, utf8Encode } from "./internal/text.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

/**
 * A vCard file containing zero or more `VCARD` entries.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface AddressBook extends Pipeable.Pipeable {
  readonly _tag: "AddressBook"
  readonly cards: ReadonlyArray<Component>
}

/**
 * A typed email or phone entry on a contact.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ContactValue {
  readonly value: string
  readonly type?: string | undefined
}

/**
 * A new vCard 4.0 contact.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Contact {
  readonly _tag: "Contact"
  readonly fullName: string
  readonly givenName?: string | undefined
  readonly familyName?: string | undefined
  readonly organization?: string | undefined
  readonly title?: string | undefined
  readonly emails?: ReadonlyArray<string | ContactValue> | undefined
  readonly phones?: ReadonlyArray<string | ContactValue> | undefined
  readonly url?: string | undefined
  readonly note?: string | undefined
  readonly uid?: string | undefined
}

/**
 * A contact already in an address book, preserving all raw properties when kept.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ContactNode {
  readonly _tag: "ContactNode"
  readonly fullName: string | undefined
  readonly organization: string | undefined
  readonly title: string | undefined
  readonly emails: ReadonlyArray<ContactValue>
  readonly phones: ReadonlyArray<ContactValue>
  readonly url: string | undefined
  readonly note: string | undefined
  readonly component: Component
}

const make = (cards: ReadonlyArray<Component>): AddressBook => ({
  _tag: "AddressBook",
  cards,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * Creates a new vCard contact.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const contact = (options: Omit<Contact, "_tag">): Contact => ({ _tag: "Contact", ...options })

/**
 * An empty address book.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: AddressBook = /*#__PURE__*/ make([])

const toContactValue = (item: ContentLine): ContactValue => {
  const type = getParam(item, "TYPE")[0] ??
    Arr.findFirst(item.params, ([key, vals]) => vals.length === 0 && key !== "PREF").pipe(
      Option.map(([key]) => key),
      Option.getOrUndefined
    )
  return {
    value: item.value,
    ...(type === undefined ? {} : { type: Str.toLowerCase(type) })
  }
}

const readText = (component: Component, name: string): string | undefined => {
  const found = getLine(component, name)
  return found === undefined ? undefined : unescapeText(found.value)
}

const toContactNode = (component: Component): ContactNode => ({
  _tag: "ContactNode",
  fullName: readText(component, "FN"),
  organization: readText(component, "ORG"),
  title: readText(component, "TITLE"),
  emails: Arr.map(getLines(component, "EMAIL"), toContactValue),
  phones: Arr.map(getLines(component, "TEL"), toContactValue),
  url: getLine(component, "URL")?.value,
  note: readText(component, "NOTE"),
  component
})

const renderContact = (input: Contact): Component => {
  const lines: Array<ContentLine> = [
    line("VERSION", "4.0"),
    line("FN", escapeText(input.fullName))
  ]
  if (input.givenName !== undefined || input.familyName !== undefined) {
    lines.push(line("N", `${escapeText(input.familyName ?? "")};${escapeText(input.givenName ?? "")};;;`))
  }
  if (input.organization !== undefined) lines.push(line("ORG", escapeText(input.organization)))
  if (input.title !== undefined) lines.push(line("TITLE", escapeText(input.title)))
  for (const item of input.emails ?? []) {
    const entry = typeof item === "string" ? { value: item } : item
    lines.push(line("EMAIL", entry.value, entry.type === undefined ? [] : [["TYPE", [entry.type]]]))
  }
  for (const item of input.phones ?? []) {
    const entry = typeof item === "string" ? { value: item } : item
    lines.push(line("TEL", entry.value, entry.type === undefined ? [] : [["TYPE", [entry.type]]]))
  }
  if (input.url !== undefined) lines.push(line("URL", input.url))
  if (input.note !== undefined) lines.push(line("NOTE", escapeText(input.note)))
  if (input.uid !== undefined) lines.push(line("UID", input.uid))
  return { name: "VCARD", lines, children: [] }
}

/**
 * Lists the contacts in an address book, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const contacts = (self: AddressBook): ReadonlyArray<ContactNode> => Arr.map(self.cards, toContactNode)

/**
 * Adds contacts at the end of an address book.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (items: ReadonlyArray<Contact | ContactNode>): (self: AddressBook) => AddressBook
  (self: AddressBook, items: ReadonlyArray<Contact | ContactNode>): AddressBook
} = /*#__PURE__*/ dual(2, (self: AddressBook, items: ReadonlyArray<Contact | ContactNode>): AddressBook =>
  make([
    ...self.cards,
    ...Arr.map(items, (item) => item._tag === "ContactNode" ? item.component : renderContact(item))
  ]))

/**
 * Replaces each contact with the contacts returned by `f`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (node: ContactNode) => ReadonlyArray<Contact | ContactNode>): (self: AddressBook) => AddressBook
  (self: AddressBook, f: (node: ContactNode) => ReadonlyArray<Contact | ContactNode>): AddressBook
} = /*#__PURE__*/ dual(
  2,
  (self: AddressBook, f: (node: ContactNode) => ReadonlyArray<Contact | ContactNode>): AddressBook =>
    make(
      Arr.flatMap(
        self.cards,
        (card) =>
          Arr.map(f(toContactNode(card)), (item) => item._tag === "ContactNode" ? item.component : renderContact(item))
      )
    )
)

/**
 * Reads one or more vCards from text.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString: (text: string) => Effect.Effect<AddressBook, OfficeError> = /*#__PURE__*/ Effect.fn(
  "Vcard.decodeString"
)(
  function*(text: string) {
    const components = yield* Effect.fromResult(parseComponents(text))
    const cards = Arr.filter(components, (item) => item.name === "VCARD")
    if (cards.length === 0) {
      return yield* OfficeError.make({ reason: Unsupported.make({ message: "Input does not contain a VCARD" }) })
    }
    return make(cards)
  }
)

/**
 * Reads one or more vCards from UTF-8 bytes.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<AddressBook, OfficeError> = (bytes) =>
  decodeString(utf8Decode(bytes))

/**
 * Serializes an address book to RFC 6350 text with CRLF line endings and 75-octet folding.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (self: AddressBook): string => self.cards.length === 0 ? "" : formatComponents(self.cards)

/**
 * Serializes an address book to UTF-8 bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: AddressBook): Effect.Effect<Uint8Array> =>
  Effect.sync(() => self.pipe(encodeString, utf8Encode))
