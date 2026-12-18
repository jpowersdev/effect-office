import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Eml, Mbox } from "@jpowersdev/effect-office"
import { DateTime, Effect, FileSystem } from "effect"

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem

  const first = Eml.make({
    from: { name: "Effect Team", email: "events@effect.website" },
    to: "ada@example.com",
    subject: "Effect 4.2 Released",
    date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
    messageId: "<release-42@effect.website>",
    text: "Effect 4.2 is out.\nFrom the changelog:\n- Faster fibers\n- Updated encoding modules\n"
  })

  const second = Eml.make({
    from: { name: "Ada Lovelace", email: "ada@example.com" },
    to: "events@effect.website",
    subject: "Re: Effect 4.2 Released",
    date: DateTime.makeUnsafe("2026-05-01T18:15:00Z"),
    messageId: "<reply-42@example.com>",
    text: "Thanks! Trying out effect-office right now.\n"
  })

  const bytes = yield* Mbox.encode([first, second])
  yield* fs.writeFile(`${import.meta.dirname}/archive.mbox`, bytes)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
