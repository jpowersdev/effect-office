import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import { bidiClass, lineLevels, resolveBidi, visualOrder } from "../src/internal/bidi.ts"

const shown = (text: string, base?: 0 | 1): string => {
  const chars = Array.from(text)
  const levels = lineLevels(resolveBidi(Arr.map(chars, bidiClass), chars, base), 0, chars.length)
  return Arr.join(Arr.map(visualOrder(levels), (i) => chars[i]!), "")
}

// Hebrew letters: \u05d0 is alef, \u05d1 bet, \u05d2 gimel; \u0627 and \u0628 are Arabic
describe("bidirectional text", () => {
  it.each([
    ["turns a word around", "a \u05d0\u05d1\u05d2 b", undefined, "a \u05d2\u05d1\u05d0 b"],
    ["starts from the right when the first letter does", "\u05d0 b", undefined, "b \u05d0"],
    ["keeps numbers in reading order", "\u05d0 12 \u05d1", undefined, "\u05d1 12 \u05d0"],
    ["keeps a separator in an Arabic number", "\u0627 1,2", undefined, "1,2 \u0627"],
    ["turns brackets with the text in them", "a (\u05d0\u05d1) c", 1, "c )\u05d1\u05d0( a"],
    ["puts a full stop at the end of the line", "\u05d0\u05d1.", undefined, ".\u05d1\u05d0"],
    ["keeps an isolate apart", "\u05d0 \u2066b 1\u2069 2", undefined, "2 \u2069b 1\u2066 \u05d0"],
    ["follows an override", "\u202eabc", 0, "cba\u202e"]
  ])("%s", (_, text, base, expected) => {
    assert.strictEqual(shown(text, base as 0 | 1 | undefined), expected)
  })
})
