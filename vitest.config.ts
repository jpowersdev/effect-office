import * as Doctest from "@effect/doctest/Plugin"
import { defineConfig } from "vitest/config"

export default defineConfig({
  plugins: [Doctest.plugin()],
  resolve: {
    alias: {
      "@jpowersdev/effect-office-cli": new URL("./packages/cli/src/index.ts", import.meta.url).pathname,
      "@jpowersdev/effect-office": new URL("./packages/effect-office/src/index.ts", import.meta.url).pathname
    }
  },
  test: {
    include: ["packages/*/test/**/*.test.ts"],
    includeSource: ["README.md", "packages/*/src/**/*.ts"],
    coverage: {
      provider: "v8",
      include: ["packages/*/src/**/*.ts"],
      exclude: ["packages/*/src/index.ts", "packages/cli/src/bin.ts"]
    }
  }
})
