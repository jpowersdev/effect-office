#!/usr/bin/env node
import * as NodeRuntime from "@effect/platform-node/NodeRuntime"
import * as NodeServices from "@effect/platform-node/NodeServices"
import { OfficeError } from "@jpowersdev/effect-office"
import * as Cause from "effect/Cause"
import * as CliError from "effect/cli/CliError"
import * as Command from "effect/cli/Command"
import * as Console from "effect/Console"
import * as Effect from "effect/Effect"
import * as Exit from "effect/Exit"
import * as Option from "effect/Option"
import * as Schema from "effect/Schema"
import pkg from "../package.json" with { type: "json" }
import { executeRunScript, officeCommand } from "./cli.ts"
import { CliOpError, CliSilentFailure, failOp } from "./errors.ts"

const rawArgs = process.argv.slice(2)

const handlePipeError = (err: NodeJS.ErrnoException): void => {
  if (err.code === "EPIPE") {
    process.exit(0)
  }
  throw err
}
process.stdout.on("error", handlePipeError)
process.stderr.on("error", handlePipeError)

const extractExitCode = (exit: Exit.Exit<unknown, unknown>): number => {
  if (Exit.isSuccess(exit)) return 0
  const err = Cause.findErrorOption(exit.cause)
  if (Option.isSome(err) && Schema.is(CliSilentFailure)(err.value)) {
    return err.value.code ?? 1
  }
  return 1
}

// Intercept `office run <script> [args...]` before effect/cli parses flags so
// script flags (like --out, -v, --help) pass straight through without needing `--`.
const program = rawArgs[0] === "run" &&
    rawArgs[1] !== undefined &&
    rawArgs[1] !== "-h" &&
    rawArgs[1] !== "--help"
  ? (() => {
    const scriptArg = rawArgs[1] === "--" ? rawArgs[2] : rawArgs[1]
    const forwarded = rawArgs[1] === "--" ? rawArgs.slice(3) : rawArgs.slice(2)
    return scriptArg === undefined
      ? Effect.fail(failOp("Missing script path for `office run <script.ts> [args...]`"))
      : executeRunScript(scriptArg, forwarded)
  })()
  : Command.run(officeCommand, { version: pkg.version })

program.pipe(
  Effect.tapCause((cause) => {
    const failure = Cause.findErrorOption(cause)
    if (Option.isSome(failure)) {
      if (Schema.is(CliSilentFailure)(failure.value) || CliError.isCliError(failure.value)) {
        return Effect.void
      }
      if (Schema.is(CliOpError)(failure.value)) {
        return Console.error(`office: ${failure.value.message}`)
      }
      if (Schema.is(OfficeError.OfficeError)(failure.value)) {
        return Console.error(`office: ${failure.value.message}`)
      }
    }
    const squashed = Cause.squash(cause)
    if (Schema.is(OfficeError.OfficeError)(squashed)) {
      return Console.error(`office: ${squashed.message}`)
    }
    return cause.pipe(Cause.pretty, Console.error)
  }),
  Effect.provide(NodeServices.layer),
  NodeRuntime.runMain({
    disableErrorReporting: true,
    teardown: (exit, onExit) => {
      const code = extractExitCode(exit)
      const flush = (stream: NodeJS.WriteStream, next: () => void): void => {
        if (!stream.writable || stream.destroyed) {
          next()
          return
        }
        let settled = false
        const done = () => {
          if (!settled) {
            settled = true
            next()
          }
        }
        stream.write("", (err) => {
          if (err !== null && err !== undefined && (err as NodeJS.ErrnoException).code === "EPIPE") {
            done()
            return
          }
          done()
        })
      }
      // Flush stdout & stderr before exiting so large piped output is never truncated
      flush(process.stdout, () => {
        flush(process.stderr, () => {
          onExit(code)
        })
      })
    }
  })
)
