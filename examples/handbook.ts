import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Convert, Epub, Markdown } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const source = `# Effect Pocket Guide

Build typed, composable TypeScript programs with structured concurrency.

## Core Primitives

- \`Effect.gen\` for sequential workflows
- \`Layer\` for dependency injection
- \`Schedule\` for retries and polling

## Streaming

Compose backpressured pipelines with \`Stream\` and \`Channel\`.
`

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const book = Convert.markdownToEpub(Markdown.decodeString(source), {
    title: "Effect Pocket Guide",
    author: "Effect Team"
  })
  const bytes = yield* Epub.encode(book)
  yield* fs.writeFile(`${import.meta.dirname}/handbook.epub`, bytes)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
