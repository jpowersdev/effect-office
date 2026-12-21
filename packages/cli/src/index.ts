/**
 * `@jpowersdev/effect-office-cli` — standalone `office` CLI and programmatic helpers.
 *
 * @since 0.1.0
 */
import * as Command from "effect/cli/Command"
import * as Effect from "effect/Effect"
import pkg from "../package.json" with { type: "json" }
import { executeRunScript, officeCommand } from "./cli.ts"
import { failOp } from "./errors.ts"

export { officeCommand } from "./cli.ts"
export { diffBytes, type DiffOptions, type DiffResult } from "./diff.ts"
export { CliOpError, CliSilentFailure } from "./errors.ts"
export { formatDetect, formatInspection, inspectBytes, type InspectionSummary, type InspectOptions } from "./inspect.ts"
export {
  applyPatch,
  type ApplyPatchOptions,
  decodePatchJson,
  type PatchOp,
  PatchOpSchema,
  type PatchSpec,
  PatchSpecSchema
} from "./patch.ts"
export {
  addTemplate,
  defaultRegistryDir,
  instantiateTemplate,
  listTemplates,
  removeTemplate,
  resolveTemplate,
  type TemplateEntry
} from "./templates.ts"

/**
 * Runs the `office` CLI with an explicit argument array (excluding `node` and script path).
 *
 * @since 0.1.0
 */
export const runCli = (args: ReadonlyArray<string>) =>
  args[0] === "run" &&
    args[1] !== undefined &&
    args[1] !== "-h" &&
    args[1] !== "--help"
    ? (() => {
      const scriptArg = args[1] === "--" ? args[2] : args[1]
      const forwarded = args[1] === "--" ? args.slice(3) : args.slice(2)
      return scriptArg === undefined
        ? Effect.fail(failOp("Missing script path for `office run <script.ts> [args...]`"))
        : executeRunScript(scriptArg, forwarded)
    })()
    : Command.runWith(officeCommand, { version: pkg.version })(args)
