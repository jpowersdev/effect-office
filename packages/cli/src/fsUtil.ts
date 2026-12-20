import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Option from "effect/Option"
import * as Path from "effect/Path"
import type * as PlatformError from "effect/PlatformError"
import * as Random from "effect/Random"
import * as Str from "effect/String"
import { type CliOpError, failOp } from "./errors.ts"

const maxSymlinkHops = 40

const splitRawSegments = (value: string, sep: string): Array<string> => {
  const parts = sep === "\\" ? Str.split(/[\\/]+/)(value) : Str.split("/")(value)
  const out: Array<string> = []
  for (const part of parts) {
    if (part.length > 0) out.push(part)
  }
  return out
}

const isNotFound = (err: PlatformError.PlatformError): boolean => err.reason._tag === "NotFound"

/**
 * Resolves `rawPath` following symlinks segment-by-segment in POSIX/OS order
 * (expanding each symlink before processing subsequent `..` segments), using
 * platform-specific path separators and validating intermediate directory
 * components so non-directory or missing `..` traversals fail like the OS.
 */
export const resolveWriteTarget = (
  rawPath: string
): Effect.Effect<string, CliOpError, FileSystem.FileSystem | Path.Path> =>
  Effect.gen(function*() {
    const fs = yield* FileSystem.FileSystem
    const pathApi = yield* Path.Path
    const sep = pathApi.sep
    const isAbs = pathApi.isAbsolute(rawPath)
    const base = isAbs ? rawPath : process.cwd()
    const root = pathApi.parse(base).root || sep
    let current = root
    const queue: Array<string> = isAbs
      ? splitRawSegments(Str.slice(root.length)(rawPath), sep)
      : [...splitRawSegments(Str.slice(root.length)(process.cwd()), sep), ...splitRawSegments(rawPath, sep)]
    const endsWithSep = (p: string): boolean => Str.endsWith("/")(p) || (sep === "\\" && Str.endsWith("\\")(p))
    let mustBeDir = endsWithSep(rawPath)

    const requireExistingDir = (dirPath: string): Effect.Effect<void, CliOpError> =>
      fs.lstat(dirPath).pipe(
        Effect.mapError((err) => failOp(`Invalid path "${rawPath}": cannot traverse "${dirPath}": ${String(err)}`)),
        Effect.flatMap((st) =>
          st.type === "Directory"
            ? Effect.void
            : Effect.fail(failOp(`Not a directory: "${dirPath}" while resolving "${rawPath}"`))
        )
      )

    let hops = 0
    while (queue.length > 0) {
      const seg = queue.shift()!
      if (seg === ".") {
        yield* requireExistingDir(current)
        continue
      }
      if (seg === "..") {
        yield* requireExistingDir(current)
        current = pathApi.dirname(current)
        continue
      }
      const candidate = pathApi.join(current, seg)
      const stOpt = yield* fs.lstat(candidate).pipe(
        Effect.asSome,
        Effect.catch((err) =>
          isNotFound(err)
            ? Effect.succeed(Option.none<FileSystem.File.Info>())
            : Effect.fail(failOp(`Could not inspect path "${candidate}" while resolving "${rawPath}": ${String(err)}`))
        )
      )
      if (Option.isSome(stOpt)) {
        const st = stOpt.value
        if (st.type === "SymbolicLink") {
          hops++
          if (hops > maxSymlinkHops) {
            return yield* failOp(`Too many levels of symbolic links while resolving "${rawPath}"`)
          }
          const linkTarget = yield* fs.readLink(candidate).pipe(
            Effect.mapError((err) => failOp(`Could not read symlink "${candidate}": ${String(err)}`))
          )
          if (queue.length === 0 && endsWithSep(linkTarget)) mustBeDir = true
          if (pathApi.isAbsolute(linkTarget)) {
            const linkRoot = pathApi.parse(linkTarget).root || sep
            current = linkRoot
            const nextSegs = splitRawSegments(Str.slice(linkRoot.length)(linkTarget), sep)
            queue.unshift(...nextSegs)
          } else {
            const nextSegs = splitRawSegments(linkTarget, sep)
            queue.unshift(...nextSegs)
          }
        } else if (st.type !== "Directory" && (queue.length > 0 || mustBeDir)) {
          return yield* failOp(`Not a directory: "${candidate}" while resolving "${rawPath}"`)
        } else {
          current = candidate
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
