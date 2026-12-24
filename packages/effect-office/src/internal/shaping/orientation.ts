/**
 * How characters stand in vertical text: upright, or turned a quarter to the right.
 *
 * @internal
 */
import * as Str from "effect/String"
import { orientationRuns } from "./orientationData.ts"

/** `turned` characters stay as they are when the font has no form of them for vertical text. */
export type Orientation = "sideways" | "upright" | "turned"

let starts: Uint32Array | undefined
let ends: Uint32Array | undefined
let kinds: Uint8Array | undefined

const readRuns = (): void => {
  const runs = Str.split(" ")(orientationRuns)
  starts = new Uint32Array(runs.length)
  ends = new Uint32Array(runs.length)
  kinds = new Uint8Array(runs.length)
  let at = 0
  for (const [i, run] of runs.entries()) {
    const [, gap, more, kind] = /^([0-9a-f]+)(?:-([0-9a-f]+))?:(\d)$/.exec(run)!
    at += Number.parseInt(gap!, 16)
    starts[i] = at
    at += (more === undefined ? 0 : Number.parseInt(more, 16)) + 1
    ends[i] = at
    kinds[i] = Number(kind)
  }
}

/** How a character stands in vertical text, by Unicode's UAX #50. */
export const orientationOf = (code: number): Orientation => {
  if (code < 0xa7) return "sideways"
  if (starts === undefined) readRuns()
  let low = 0
  let high = starts!.length
  while (low < high) {
    const middle = (low + high) >> 1
    if (code >= ends![middle]!) low = middle + 1
    else high = middle
  }
  if (low === starts!.length || code < starts![low]!) return "sideways"
  return kinds![low] === 3 ? "turned" : "upright"
}

/** Scripts that are written downwards to begin with, and whose fonts have them lying on their side. */
export const verticalScripts: ReadonlySet<string> = new Set(["Mong", "Phag"])
