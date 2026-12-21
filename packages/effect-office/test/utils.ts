import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Opc from "../src/Opc.ts"

export const fixture = Effect.fnUntraced(function*(name: string) {
  const fs = yield* FileSystem.FileSystem
  return yield* fs.readFile(`${import.meta.dirname}/fixtures/${name}`)
})

const decoder = new TextDecoder("latin1")

/** Lists the parts that were added, removed or written differently. */
export const changedParts = Effect.fnUntraced(function*(before: Uint8Array, after: Uint8Array) {
  const [a, b] = yield* Effect.all([Opc.decode(before), Opc.decode(after)], { concurrency: 1 })
  const content = (pkg: Opc.Package, path: string) => decoder.decode(pkg.parts.get(path)?.bytes)
  const paths = [...new Set([...a.parts.keys(), ...b.parts.keys()])].sort()
  return Arr.filter(paths, (path) => a.parts.has(path) !== b.parts.has(path) || content(a, path) !== content(b, path))
})
