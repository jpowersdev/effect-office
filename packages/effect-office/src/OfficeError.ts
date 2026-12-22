/**
 * Typed errors shared across all `effect-office` modules.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Schema from "effect/Schema"

/**
 * The bytes are not a zip archive that can be read.
 *
 * @stability experimental
 * @category errors
 * @since 0.1.0
 */
export class InvalidArchive
  extends Schema.TaggedError<InvalidArchive, { readonly brand: unique symbol }>()("InvalidArchive", {
    message: Schema.String,
    cause: Schema.Defect()
  })
{}

/**
 * A part is not well-formed XML, or an edit put text in it that XML cannot hold.
 *
 * @stability experimental
 * @category errors
 * @since 0.1.0
 */
export class InvalidXml extends Schema.TaggedError<InvalidXml, { readonly brand: unique symbol }>()("InvalidXml", {
  path: Schema.String,
  message: Schema.String,
  cause: Schema.Defect()
}) {}

/**
 * The archive lacks a part that the format requires.
 *
 * @stability experimental
 * @category errors
 * @since 0.1.0
 */
export class MissingPart extends Schema.TaggedError<MissingPart, { readonly brand: unique symbol }>()("MissingPart", {
  path: Schema.String,
  message: Schema.String
}) {}

/**
 * The file is valid, but is another format or uses markup this library cannot edit.
 *
 * @stability experimental
 * @category errors
 * @since 0.1.0
 */
export class Unsupported extends Schema.TaggedError<Unsupported, { readonly brand: unique symbol }>()("Unsupported", {
  message: Schema.String
}) {}

/**
 * The file has no sheet, layout, style or column with the name that was asked for.
 *
 * @stability experimental
 * @category errors
 * @since 0.1.0
 */
export class NotFound extends Schema.TaggedError<NotFound, { readonly brand: unique symbol }>()("NotFound", {
  message: Schema.String
}) {}

/**
 * The file is encrypted, and it could not be opened: no password was given, the password
 * was wrong, or it is locked with something other than a password (such as a
 * certificate).
 *
 * @stability experimental
 * @category errors
 * @since 0.6.0
 */
export class Encrypted extends Schema.TaggedError<Encrypted, { readonly brand: unique symbol }>()("Encrypted", {
  message: Schema.String,
  /** Whether a password was given (and was wrong, or could not open this kind of encryption). */
  passwordGiven: Schema.Boolean
}) {}

/**
 * Error raised when an Office file cannot be read, edited or written.
 *
 * **Details**
 *
 * `reason` says what went wrong. Pure edits throw this error for mistakes in the
 * calling code, such as an address that is not a cell.
 *
 * @stability experimental
 * @category errors
 * @since 0.1.0
 */
export class OfficeError extends Schema.TaggedError<OfficeError, { readonly brand: unique symbol }>()("OfficeError", {
  reason: Schema.Union([InvalidArchive, InvalidXml, MissingPart, Unsupported, NotFound, Encrypted])
}) {
  override get message(): string {
    return this.reason.message
  }
}
