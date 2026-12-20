/**
 * `@jpowersdev/effect-office-cli` — standalone `office` CLI and programmatic helpers.
 *
 * @since 0.1.0
 */
import * as Command from "effect/cli/Command"
import pkg from "../package.json" with { type: "json" }
import { officeCommand } from "./cli.ts"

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
export const runCli = (args: ReadonlyArray<string>) => Command.runWith(officeCommand, { version: pkg.version })(args)
