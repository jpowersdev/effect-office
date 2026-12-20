import * as Str from "effect/String"
import * as Module from "node:module"

const cliParentUrl = import.meta.url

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
        return nextResolve(specifier, context)
      } catch {
        return nextResolve(specifier, { ...context, parentURL: cliParentUrl })
      }
    }
    return nextResolve(specifier, context)
  }
})
