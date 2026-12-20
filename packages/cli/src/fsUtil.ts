import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Path from "effect/Path"
import * as Random from "effect/Random"
import { type CliOpError, failOp } from "./errors.ts"

/**
 * Writes `bytes` to a sibling temporary file in the same directory and
 * atomically renames it into place, cleaning up the temporary file on failure.
 */
export const writeFileAtomic = (
  filePath: string,
  bytes: Uint8Array
): Effect.Effect<void, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const resolved = pathApi.resolve(filePath)
    const dir = pathApi.dirname(resolved)
    yield* fs.makeDirectory(dir, { recursive: true }).pipe(
      Effect.mapError((err) => failOp(`Could not create directory "${dir}": ${String(err)}`))
    )
    const now = yield* DateTime.now
    const rand = yield* Random.nextIntBetween(0, 1_000_000_000)
    const tmpPath = pathApi.join(
      dir,
      `.${pathApi.basename(resolved)}.${process.pid}.${DateTime.toEpochMillis(now)}.${rand}.tmp`
    )
    yield* fs.writeFile(tmpPath, bytes).pipe(
      Effect.tapError(() => fs.remove(tmpPath).pipe(Effect.ignore)),
      Effect.mapError((err) => failOp(`Could not write "${filePath}": ${String(err)}`))
    )
    yield* fs.rename(tmpPath, resolved).pipe(
      Effect.tapError(() => fs.remove(tmpPath).pipe(Effect.ignore)),
      Effect.mapError((err) => failOp(`Could not finalize "${filePath}": ${String(err)}`))
    )
  })

/** Writes a UTF-8 string atomically via `writeFileAtomic`. */
export const writeTextAtomic = (
  filePath: string,
  text: string
): Effect.Effect<void, CliOpError, FileSystem.FileSystem | Path.Path> =>
  writeFileAtomic(filePath, new TextEncoder().encode(text))
