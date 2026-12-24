/**
 * Small helpers for whole numbers and the codes of characters.
 *
 * @internal
 */
import * as Option from "effect/Option"
import * as Str from "effect/String"

/** Whether a whole number is one of `first` to `last`. */
export const isWithin = (value: number, first: number, last: number): boolean => (value - first) >>> 0 <= last - first

/** The code of the first character of a text. */
export const codeOf = (text: string): number => Option.getOrElse(Str.codePointAt(0)(text), () => 0)
