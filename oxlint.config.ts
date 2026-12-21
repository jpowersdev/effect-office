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
    }
  ]
})
