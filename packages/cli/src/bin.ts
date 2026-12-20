#!/usr/bin/env node
import * as NodeRuntime from "@effect/platform-node/NodeRuntime"
import * as NodeServices from "@effect/platform-node/NodeServices"
import * as Cause from "effect/Cause"
import * as CliError from "effect/cli/CliError"
import * as Command from "effect/cli/Command"
import * as Console from "effect/Console"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Schema from "effect/Schema"
import pkg from "../package.json" with { type: "json" }
import { officeCommand } from "./cli.ts"
import { CliOpError, CliSilentFailure } from "./errors.ts"

Command.run(officeCommand, { version: pkg.version }).pipe(
  Effect.tapCause((cause) => {
    const failure = Cause.findErrorOption(cause)
    if (Option.isSome(failure)) {
      if (Schema.is(CliSilentFailure)(failure.value)) {
        if (failure.value.code !== undefined) process.exitCode = failure.value.code
        return Effect.void
      }
      if (CliError.isCliError(failure.value)) {
        return Effect.void
      }
      if (Schema.is(CliOpError)(failure.value)) {
        return Console.error(`office: ${failure.value.message}`)
      }
    }
    return cause.pipe(Cause.pretty, Console.error)
  }),
  Effect.provide(NodeServices.layer),
  NodeRuntime.runMain({ disableErrorReporting: true })
)
