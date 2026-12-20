import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Option from "effect/Option"
import * as Path from "effect/Path"
import * as Random from "effect/Random"
import { type CliOpError, failOp } from "./errors.ts"

/**
 * Writes `bytes` to a sibling temporary file in the target's real directory,
 * follows an existing symlink target so in-place edits update the real file
 * without replacing the link, preserves existing permissions, and atomically
 * renames the temporary file into place.
 */
export const writeFileAtomic = (
  filePath: string,
  bytes: Uint8Array
): Effect.Effect<void, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const realExisting = yield* fs.realPath(filePath).pipe(Effect.option)
    let target: string
    if (Option.isSome(realExisting)) {
      target = realExisting.value
    } else {
      const realParent = yield* fs.realPath(pathApi.dirname(filePath)).pipe(Effect.option)
      target = Option.isSome(realParent)
        ? pathApi.join(realParent.value, pathApi.basename(filePath))
        : pathApi.resolve(filePath)
    }
    const dir = pathApi.dirname(target)
    yield* fs.makeDirectory(dir, { recursive: true }).pipe(
      Effect.mapError((err) => failOp(`Could not create directory "${dir}": ${String(err)}`))
    )
    const existingStat = yield* fs.stat(target).pipe(Effect.option)
    const existingMode = Option.isSome(existingStat) ? existingStat.value.mode & 0o7777 : undefined
    const now = yield* DateTime.now
    const rand = yield* Random.nextIntBetween(0, 1_000_000_000)
    const tmpPath = pathApi.join(
      dir,
      `.${pathApi.basename(target)}.${process.pid}.${DateTime.toEpochMillis(now)}.${rand}.tmp`
    )
    yield* fs.writeFile(
      tmpPath,
      bytes,
      existingMode === undefined ? undefined : { mode: existingMode & 0o777 }
    ).pipe(
      Effect.tapError(() => fs.remove(tmpPath).pipe(Effect.ignore)),
      Effect.mapError((err) => failOp(`Could not write "${filePath}": ${String(err)}`))
    )
    if (existingMode !== undefined) {
      yield* fs.chmod(tmpPath, existingMode).pipe(
        Effect.tapError(() => fs.remove(tmpPath).pipe(Effect.ignore)),
        Effect.mapError((err) => failOp(`Could not preserve permissions on "${filePath}": ${String(err)}`))
      )
    }
    yield* fs.rename(tmpPath, target).pipe(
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
