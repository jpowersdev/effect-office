/**
 * Compressing and decompressing through the platform's streams.
 *
 * @internal
 */
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import { OfficeError, Unsupported } from "../OfficeError.ts"

export type Format = "deflate" | "deflate-raw" | "gzip" | "brotli"

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

// Older runtimes and some browsers have no brotli; the constructor throws there
const streamOf = <A>(make: () => A, format: Format): Effect.Effect<A, OfficeError> =>
  Effect.try({ try: make, catch: () => unsupported(`This runtime cannot read or write ${format} data`) })

/** The data up to where it is damaged, or `undefined` once it grows past `limit` bytes. */
export const decompressUpTo = (
  bytes: Uint8Array,
  format: Format,
  limit: number
): Effect.Effect<{ readonly data: Uint8Array; readonly damaged: boolean } | undefined, OfficeError> =>
  Effect.gen(function*() {
    const transform = yield* streamOf(() => new DecompressionStream(format), format)
    const reader = new Blob([new Uint8Array(bytes)]).stream().pipeThrough(transform).getReader()
    const chunks: Array<Uint8Array> = []
    let size = 0
    while (true) {
      const next = yield* Effect.tryPromise({ try: () => reader.read(), catch: () => "damaged" as const }).pipe(
        Effect.orElseSucceed(() => undefined)
      )
      if (next === undefined || next.value === undefined) {
        return { data: Bytes.concat(chunks), damaged: next === undefined }
      }
      size += next.value.length
      if (size > limit) {
        yield* Effect.promise(() => reader.cancel().catch(() => undefined))
        return undefined
      }
      chunks.push(next.value)
    }
  })

export const compress = (bytes: Uint8Array, format: Format): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const transform = yield* streamOf(() => new CompressionStream(format), format)
    return yield* Effect.tryPromise({
      try: () =>
        new Response(new Blob([new Uint8Array(bytes)]).stream().pipeThrough(transform))
          .arrayBuffer()
          .then((buffer) => new Uint8Array(buffer)),
      catch: (cause) => unsupported(`Compression failed: ${String(cause)}`)
    })
  })
