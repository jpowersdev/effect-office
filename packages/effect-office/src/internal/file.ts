import * as Effect from "effect/Effect"
import * as Pipeable from "effect/Pipeable"
import { MissingPart, OfficeError, Unsupported } from "../OfficeError.ts"
import * as Opc from "../Opc.ts"

export interface File<Tag extends string> extends Pipeable.Pipeable {
  readonly _tag: Tag
  readonly package: Opc.Package
  /** Path of the part that the rest of the file hangs off. */
  readonly main: string
}

export const makeFile = <Tag extends string>(tag: Tag, pkg: Opc.Package, main: string): File<Tag> => ({
  _tag: tag,
  package: pkg,
  main,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/** Opens a package and checks that its main part is the expected format. */
export const openFile = Effect.fnUntraced(function*<Tag extends string>(tag: Tag, bytes: Uint8Array, options: {
  readonly root: string
  readonly xmlns: string
  readonly namespace: string
}) {
  const pkg = yield* Opc.decode(bytes)
  const main = Opc.related(pkg, "", "officeDocument")[0]
  if (main === undefined) {
    return yield* OfficeError.make({
      reason: MissingPart.make({ path: "", message: "The package does not name a main part" })
    })
  }
  const parsed = yield* Opc.parseParts(pkg, [main])
  const root = Opc.getXml(parsed, main)
  // Other producers can bind another prefix, or the ISO strict namespace
  if (root?.name !== options.root || root.attributes[options.xmlns] !== options.namespace) {
    return yield* OfficeError.make({
      reason: Unsupported.make({ message: `${main} is <${root?.name}>, not a transitional <${options.root}>` })
    })
  }
  return makeFile(tag, parsed, main)
})
