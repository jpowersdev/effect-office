import * as Str from "effect/String"
import * as Module from "node:module"
import { pathToFileURL } from "node:url"

const cliParentUrl = import.meta.url
const cliRequire = Module.createRequire(cliParentUrl)

const isProvidedPackage = (specifier: string): boolean =>
  specifier === "@jpowersdev/effect-office" ||
  Str.startsWith("@jpowersdev/effect-office/")(specifier) ||
  specifier === "effect" ||
  Str.startsWith("effect/")(specifier) ||
  specifier === "@effect/platform-node" ||
  Str.startsWith("@effect/platform-node/")(specifier)

Module.registerHooks({
  resolve(specifier, context, nextResolve) {
    if (isProvidedPackage(specifier)) {
      try {
        return nextResolve(specifier, { ...context, parentURL: cliParentUrl })
      } catch {
        try {
          return {
            url: pathToFileURL(cliRequire.resolve(specifier)).href,
            shortCircuit: true
          }
        } catch {
          return nextResolve(specifier, context)
        }
      }
    }
    return nextResolve(specifier, context)
  }
})
