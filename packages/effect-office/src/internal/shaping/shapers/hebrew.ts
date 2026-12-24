/**
 * Shapes Hebrew: puts letters and points together for fonts that do not place points.
 *
 * @internal
 */
import * as Str from "effect/String"
import * as Characters from "../characters.ts"
import { codeOf } from "../numbers.ts"
import type { Shaper } from "../shaper.ts"

// Combining classes as `combiningClassOf` changes them
const patah = 20
const qamats = 21
const sheva = 22
const hiriq = 23
const meteg = 25
const below = 220

// A letter, a point and the character of both. Unicode does not put these together.
const pairs = "\u05d9\u05b4\ufb1d\u05f2\u05b7\ufb1f\u05d0\u05b7\ufb2e\u05d0\u05b8\ufb2f\u05d5\u05b9\ufb4b" +
  "\u05d1\u05bf\ufb4c\u05db\u05bf\ufb4d\u05e4\u05bf\ufb4e\u05e9\u05c1\ufb2a\ufb49\u05c1\ufb2c\u05e9\u05c2\ufb2b" +
  "\ufb49\u05c2\ufb2d\ufb2a\u05bc\ufb2c\ufb2b\u05bc\ufb2d\u05d0\u05bc\ufb30\u05d1\u05bc\ufb31\u05d2\u05bc\ufb32" +
  "\u05d3\u05bc\ufb33\u05d4\u05bc\ufb34\u05d5\u05bc\ufb35\u05d6\u05bc\ufb36\u05d8\u05bc\ufb38\u05d9\u05bc\ufb39" +
  "\u05da\u05bc\ufb3a\u05db\u05bc\ufb3b\u05dc\u05bc\ufb3c\u05de\u05bc\ufb3e\u05e0\u05bc\ufb40\u05e1\u05bc\ufb41" +
  "\u05e3\u05bc\ufb43\u05e4\u05bc\ufb44\u05e6\u05bc\ufb46\u05e7\u05bc\ufb47\u05e8\u05bc\ufb48\u05e9\u05bc\ufb49" +
  "\u05ea\u05bc\ufb4a"
const wholes = new Map<string, number>()
for (const [, parts, whole] of Str.matchAll(/(..)(.)/g)(pairs)) wholes.set(parts!, codeOf(whole!))

export const hebrewShaper: Shaper = {
  normalization: "composed",
  zeroMarks: "late",
  fallbackPosition: true,
  positionScript: "hebr",
  putTogether: (plan, first, second) =>
    Characters.putTogether(first, second) ??
      (plan.hasMarkPositions || first > 0xffff || second > 0xffff
        ? undefined
        : wholes.get(String.fromCharCode(first, second))),
  reorderMarks: (_, buffer, start, end) => {
    const { info } = buffer
    for (let i = start + 2; i < end; i++) {
      const first = info[i - 2]!.combiningClass
      const second = info[i - 1]!
      const third = info[i]!
      if (
        (first === patah || first === qamats) &&
        (second.combiningClass === sheva || second.combiningClass === hiriq) &&
        (third.combiningClass === meteg || third.combiningClass === below)
      ) {
        buffer.mergeClusters(i - 1, i + 1)
        info[i - 1] = third
        info[i] = second
        return
      }
    }
  }
}
