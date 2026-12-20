import * as Schema from "effect/Schema"

/**
 * Operational error raised by `office` CLI commands.
 *
 * @since 0.1.0
 */
export class CliOpError extends Schema.TaggedError<CliOpError, { readonly brand: unique symbol }>()("CliOpError", {
  message: Schema.String
}) {}

/**
 * Sentinel error indicating the command already printed its diagnostic output
 * and should exit with a non-zero code without duplicating a stack trace.
 *
 * @since 0.1.0
 */
export class CliSilentFailure
  extends Schema.TaggedError<CliSilentFailure, { readonly brand: unique symbol }>()("CliSilentFailure", {
    code: Schema.optional(Schema.Finite)
  })
{}

export const failOp = (message: string): CliOpError => CliOpError.make({ message })
