/** Puts soft hyphens where a hyphenator divides the words of a text. */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import type { Hyphenator } from "../Hyphenation.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"

const softHyphen = "\u00ad"

/** Letters, with apostrophes and dashes only between them. */
const wordsPattern = /^[\p{L}\p{M}]+(?:['\u2019\u2013\u2014][\p{L}\p{M}]+)*$/u
const innerCapital = /\p{L}\p{M}*\p{Lu}/u

/** The places in a word that a line may end at. */
const divide = (hyphenate: Hyphenator, word: string): ReadonlyArray<number> => {
  const parts = hyphenate(word)
  if (Arr.join(parts, "") !== word) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: `A hyphenator must split a word without changing it, but split "${word}" into "${
          Arr.join(parts, "-")
        }"`
      })
    })
  }
  const points: Array<number> = []
  let at = 0
  for (const part of parts) {
    at += part.length
    if (at > 0 && at < word.length) points.push(at)
  }
  return Arr.dedupe(points)
}

/**
 * Adds soft hyphens to text that is in parts, such as spans of different styles. A word can
 * go over several parts, and is divided by the hyphenator of the part it starts in.
 *
 * Left whole are addresses, numbers, words with a hyphen or soft hyphen of their own, and
 * words with a capital after the first letter, which are mostly abbreviations and names.
 */
export const addSoftHyphens = (
  parts: ReadonlyArray<{ readonly text: string; readonly hyphenate: Hyphenator | undefined }>
): ReadonlyArray<string> => {
  if (Arr.every(parts, (part) => part.hyphenate === undefined)) return Arr.map(parts, (part) => part.text)
  const starts: Array<number> = []
  let whole = ""
  for (const part of parts) {
    starts.push(whole.length)
    whole += part.text
  }
  const points: Array<number> = []
  let partIndex = 0
  for (const token of Str.matchAll(/[^\s\u200b\u00a0\u202f\u2060]+/g)(whole)) {
    const core = /[\p{L}\p{M}](?:.*[\p{L}\p{M}])?/u.exec(token[0])
    if (core === null || !wordsPattern.test(core[0])) continue
    for (const word of Str.matchAll(/[\p{L}\p{M}]+/gu)(core[0])) {
      const start = (token.index ?? 0) + core.index + (word.index ?? 0)
      while (partIndex + 1 < parts.length && starts[partIndex + 1]! <= start) partIndex++
      const { hyphenate } = parts[partIndex]!
      if (hyphenate === undefined || innerCapital.test(word[0])) continue
      for (const point of divide(hyphenate, word[0])) points.push(start + point)
    }
  }
  let next = 0
  return Arr.map(parts, (part, index) => {
    const start = starts[index]!
    const end = start + part.text.length
    let out = ""
    let from = 0
    // A division between two parts goes at the end of the first, whose style the hyphen has
    while (next < points.length && points[next]! <= end) {
      out += Str.slice(from, points[next]! - start)(part.text) + softHyphen
      from = points[next]! - start
      next++
    }
    return out + Str.slice(from)(part.text)
  })
}
