/**
 * Reads the runs that the character data is kept in.
 *
 * @internal
 */
import * as Str from "effect/String"

/** Answers the value of a character, or 0 outside the runs. */
export const readCharacterRuns = (runs: string): (code: number) => number => {
  const starts: Array<number> = []
  const ends: Array<number> = []
  const values: Array<number> = []
  let last = 0
  for (const [, skip, more, value] of Str.matchAll(/([0-9a-f]+)(?:-([0-9a-f]+))?:([0-9a-f]+)/g)(runs)) {
    const start = last + Number.parseInt(skip!, 16)
    last = start + (more === undefined ? 0 : Number.parseInt(more, 16))
    starts.push(start)
    ends.push(last)
    values.push(Number.parseInt(value!, 16))
  }
  return (code) => {
    let low = 0
    let high = starts.length - 1
    while (low <= high) {
      const mid = (low + high) >> 1
      if (code < starts[mid]!) high = mid - 1
      else if (code > ends[mid]!) low = mid + 1
      else return values[mid]!
    }
    return 0
  }
}
