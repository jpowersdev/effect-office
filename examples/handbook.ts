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
  const mark = yield* fs.readFile(`${import.meta.dirname}/effect-mark.png`)
  const book = Convert.markdownToEpub(Markdown.decodeString(source), {
    title: "Effect Pocket Guide",
    author: "Effect Team"
  }).pipe(
    Epub.setMetadata({
      title: "Effect Pocket Guide",
      author: "Effect Team",
      publisher: "effect-office",
      subjects: ["Effect", "TypeScript"]
    }),
    Epub.setCover(mark),
    Epub.addStylesheet("body { font-family: system-ui, sans-serif; line-height: 1.6; }")
  )
  const bytes = yield* Epub.encode(book)
  yield* fs.writeFile(`${import.meta.dirname}/handbook.epub`, bytes)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
