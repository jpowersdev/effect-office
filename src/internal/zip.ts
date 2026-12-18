import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Stream from "effect/Stream"
import { InvalidArchive, OfficeError } from "../OfficeError.ts"

const invalidArchive = (cause: Zip.ZipError): OfficeError =>
  OfficeError.make({ reason: InvalidArchive.make({ message: cause.message, cause }) })

export const readZipFiles = (
  bytes: Uint8Array
): Effect.Effect<ReadonlyArray<readonly [string, Uint8Array]>, OfficeError> =>
  Stream.make(bytes).pipe(
    Stream.pipeThroughChannel(Zip.decode()),
    Stream.filter((entry) => entry.header.type === "File"),
    Stream.mapEffect((entry) =>
      entry.body.pipe(
        Stream.runCollect,
        Effect.map((chunks): readonly [string, Uint8Array] => [entry.header.path, Bytes.concat(chunks)])
      )
    ),
    Stream.runCollect,
    Effect.mapError(invalidArchive)
  )

export const writeZipFiles = (
  entries: ReadonlyArray<Zip.ContentEntry>
): Effect.Effect<Uint8Array, OfficeError> =>
  Stream.fromIterable(entries).pipe(
    Stream.pipeThroughChannel(Zip.encode()),
    Stream.runCollect,
    Effect.mapBoth({ onFailure: invalidArchive, onSuccess: Bytes.concat })
  )
