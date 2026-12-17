import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Eml } from "@jpowersdev/effect-office"
import { DateTime, Effect, FileSystem } from "effect"

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const doc = yield* fs.readFile(`${import.meta.dirname}/why-effect.docx`)
  const invite = yield* fs.readFile(`${import.meta.dirname}/meetup.ics`)

  const draft = Eml.make({
    from: { name: "Effect Team", email: "events@effect.website" },
    to: { name: "Ada Lovelace", email: "ada@example.com" },
    subject: "Effect Meetup — {{city}}",
    date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
    messageId: "<meetup-2026@effect.website>",
    text: "Hi Ada,\n\nAttached are the one-page Effect cheat sheet and the meetup calendar invite for {{city}}.\n",
    html:
      "<p>Hi Ada,</p><p>Attached are the one-page Effect cheat sheet and the meetup calendar invite for <b>{{city}}</b>.</p>",
    attachments: [
      {
        filename: "why-effect.docx",
        contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        bytes: doc
      }
    ]
  })

  // Round-trip edit: fill the placeholder and attach the calendar invite
  const bytes = yield* Eml.encode(draft)
  const received = yield* Eml.decode(bytes)
  const ready = received.pipe(
    Eml.replaceText("{{city}}", "San Francisco"),
    Eml.attach({ filename: "meetup.ics", contentType: "text/calendar; charset=utf-8", bytes: invite })
  )
  const edited = yield* Eml.encode(ready)
  yield* fs.writeFile(`${import.meta.dirname}/invite.eml`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
