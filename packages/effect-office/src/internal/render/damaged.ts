/**
 * How the image decoders give up on a part that breaks the rules of its format.
 *
 * @internal
 */
import * as Schema from "effect/Schema"

/** Never leaves a decoder: it is caught where the rest of the image can still be shown. */
export class Damaged extends Schema.TaggedError<Damaged, { readonly brand: unique symbol }>()("Damaged", {
  message: Schema.String
}) {}

export const isDamaged = Schema.is(Damaged)

export const damaged = (message: string): never => {
  throw Damaged.make({ message })
}
