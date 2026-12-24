import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import { readFileSync } from "node:fs"
import { brotliDecompressSync } from "node:zlib"
import { lineStarts } from "../src/internal/lineStarts.ts"

// Unicode's own tests: characters, with a "/" where a line may end and an "x" where it may not
const tests = Str.split("\n")(new TextDecoder().decode(
  brotliDecompressSync(readFileSync(new URL("./fixtures/unicode/line-breaks.txt.br", import.meta.url)))
))

// The tests know no words, so a letter of Thai after a mark on nothing goes with the mark
const withWords = /(?:0E31|102C) x (?:0308 x )?0E01/

const sameNumbers = Arr.makeEquivalence<number>((a, b) => a === b)

it("breaks lines where all of Unicode's tests say", () => {
  const wrong: Array<string> = []
  for (const test of tests) {
    const items = Str.split(" ")(test)
    const chars = Arr.map(
      Arr.filter(items, (_, i) => i % 2 === 1),
      (code) => String.fromCodePoint(Number.parseInt(code, 16))
    )
    const expected = Arr.filter(Arr.makeBy(chars.length - 1, (i) => i + 1), (at) => items[at * 2] === "/")
    const found = lineStarts(chars, 0, chars.length)
    if (!sameNumbers(found, expected) && !withWords.test(test)) wrong.push(test)
  }
  assert.isAbove(tests.length, 19_000)
  assert.deepStrictEqual(wrong, [])
})
