import preset, { vitestTestOverride } from "@jpowersdev/effect-library-kit/oxlint"
import { defineConfig } from "oxlint"

export default defineConfig({
  extends: [preset, vitestTestOverride],
  ignorePatterns: ["dist", "site"]
})
