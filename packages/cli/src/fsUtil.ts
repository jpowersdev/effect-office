import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Option from "effect/Option"
import * as Path from "effect/Path"
import * as Random from "effect/Random"
import * as Str from "effect/String"
import { type CliOpError, failOp } from "./errors.ts"

const maxSymlinkHops = 40

const splitRawSegments = (value: string): Array<string> => {
  const out: Array<string> = []
  for (const part of Str.split(/[\\/]+/)(value)) {
    if (part.length > 0) out.push(part)
  }
  return out
}

/**
 * Resolves `rawPath` following symlinks segment-by-segment in POSIX/OS order
 * (expanding each symlink before processing subsequent `..` segments), unlike
 * Node's JS `fs.realpath` which collapses `..` lexically first. Works even
 * when trailing path segments do not yet exist (including dangling symlinks).
 */
export const resolveWriteTarget = (
  rawPath: string
): Effect.Effect<string, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const isAbs = pathApi.isAbsolute(rawPath)
    const base = isAbs ? rawPath : process.cwd()
    const root = pathApi.parse(base).root || pathApi.sep
    let current = root
    const queue: Array<string> = isAbs
      ? splitRawSegments(Str.slice(root.length)(rawPath))
      : [...splitRawSegments(Str.slice(root.length)(process.cwd())), ...splitRawSegments(rawPath)]

    let hops = 0
    while (queue.length > 0) {
      const seg = queue.shift()!
      if (seg === ".") continue
      if (seg === "..") {
        current = pathApi.dirname(current)
        continue
      }
      const candidate = pathApi.join(current, seg)
      const st = yield* fs.lstat(candidate).pipe(Effect.option)
      if (Option.isSome(st) && st.value.type === "SymbolicLink") {
        hops++
        if (hops > maxSymlinkHops) {
          return yield* failOp(`Too many levels of symbolic links while resolving "${rawPath}"`)
        }
        const linkTarget = yield* fs.readLink(candidate).pipe(
          Effect.mapError((err) => failOp(`Could not read symlink "${candidate}": ${String(err)}`))
        )
        if (pathApi.isAbsolute(linkTarget)) {
          const linkRoot = pathApi.parse(linkTarget).root || pathApi.sep
          current = linkRoot
          const nextSegs = splitRawSegments(Str.slice(linkRoot.length)(linkTarget))
          queue.unshift(...nextSegs)
        } else {
          const nextSegs = splitRawSegments(linkTarget)
          queue.unshift(...nextSegs)
        }
      } else {
        current = candidate
      }
    }
    return current
  })

/**
 * Writes `bytes` to a sibling temporary file in the target's real directory,
 * optionally following symlinks via `resolveWriteTarget` (default `true`),
 * preserves existing file permissions, and atomically renames into place.
 */
export const writeFileAtomic = (
  filePath: string,
  bytes: Uint8Array,
  options?: { readonly followSymlinks?: boolean | undefined }
): Effect.Effect<void, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const target = options?.followSymlinks === false
      ? pathApi.resolve(filePath)
      : yield* resolveWriteTarget(filePath)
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
  text: string,
  options?: { readonly followSymlinks?: boolean | undefined }
): Effect.Effect<void, CliOpError, FileSystem.FileSystem | Path.Path> =>
  writeFileAtomic(filePath, new TextEncoder().encode(text), options)
