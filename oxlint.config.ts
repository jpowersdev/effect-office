import preset, { vitestTestOverride } from "@jpowersdev/effect-library-kit/oxlint"
import { defineConfig } from "oxlint"

export default defineConfig({
  extends: [preset, vitestTestOverride],
  ignorePatterns: ["dist", "packages/*/dist", "site"],
  overrides: [
    {
      files: ["packages/effect-office/src/**"],
      excludeFiles: ["packages/effect-office/src/internal/**", "packages/effect-office/src/index.ts"],
      rules: { "effecttsgo/api-stability-leak": "error" }
    },
    {
      files: ["packages/*/src/internal/**"],
      plugins: ["unicorn"],
      rules: { "unicorn/filename-case": ["error", { case: "camelCase" }] }
    },
    {
      files: ["packages/*/test/**"],
      rules: vitestTestOverride.overrides?.[0]?.rules ?? {}
    },
    {
      // Plain Node scripts that generate source files; they do not run Effect
      files: ["scripts/**"],
      rules: {
        ...vitestTestOverride.overrides?.[0]?.rules,
        "effecttsgo/prefer-effect-array": "off",
        "effecttsgo/prefer-effect-string": "off",
        "effecttsgo/prefer-effect-record": "off",
        "effecttsgo/prefer-effect-number": "off"
      }
    }
  ]
})
