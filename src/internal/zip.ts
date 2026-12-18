import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Stream from "effect/Stream"
import { InvalidArchive, OfficeError } from "../OfficeError.ts"

const invalidArchive = (cause: Zip.ZipError): OfficeError =>
  OfficeError.make({ reason: InvalidArchive.make({ message: cause.message, cause }) })

export const readZipFilesFiltered = (
  bytes: Uint8Array,
  shouldRead: (path: string) => boolean
): Effect.Effect<ReadonlyArray<readonly [string, Uint8Array | undefined]>, OfficeError> =>
  Stream.make(bytes).pipe(
    Stream.pipeThroughChannel(Zip.decode()),
    Stream.filter((entry) => entry.header.type === "File"),
    Stream.mapEffect((entry): Effect.Effect<readonly [string, Uint8Array | undefined], Zip.ZipError> => {
      const p = entry.header.path
      if (shouldRead(p)) {
        return entry.body.pipe(
          Stream.runCollect,
          Effect.map((chunks): readonly [string, Uint8Array | undefined] => [p, Bytes.concat(chunks)])
        )
      }
      return Stream.runDrain(entry.body).pipe(Effect.as([p, undefined] as const))
    }),
    Stream.runCollect,
    Effect.mapError(invalidArchive)
  )

export const readZipFiles = (
  bytes: Uint8Array
): Effect.Effect<ReadonlyArray<readonly [string, Uint8Array]>, OfficeError> =>
  readZipFilesFiltered(bytes, () => true).pipe(
    Effect.map(
      Arr.flatMap(([path, data]): ReadonlyArray<readonly [string, Uint8Array]> =>
        data === undefined ? [] : [[path, data]]
      )
    )
  )

export const writeZipFiles = (
  entries: ReadonlyArray<Zip.ContentEntry>
): Effect.Effect<Uint8Array, OfficeError> =>
  Stream.fromIterable(entries).pipe(
    Stream.pipeThroughChannel(Zip.encode()),
    Stream.runCollect,
    Effect.mapBoth({ onFailure: invalidArchive, onSuccess: Bytes.concat })
  )
