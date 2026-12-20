import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Convert, Eml, Markdown } from "@jpowersdev/effect-office"
import { DateTime, Effect, FileSystem } from "effect"

const body = Markdown.decodeString(`Hi Ada,

Attached are the one-page **Effect** cheat sheet and the meetup calendar invite for **{{city}}**.

- Cheat sheet: \`why-effect.docx\`
- Calendar invite: \`meetup.ics\`

See the full schedule at [effect.website](https://effect.website).
`)

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const logo = yield* fs.readFile(`${import.meta.dirname}/effect-mark.png`)
  const doc = yield* fs.readFile(`${import.meta.dirname}/why-effect.docx`)
  const invite = yield* fs.readFile(`${import.meta.dirname}/meetup.ics`)

  const draft = Eml.make({
    from: { name: "Effect Team", email: "events@effect.website" },
    to: { name: "Ada Lovelace", email: "ada@example.com" },
    subject: "Effect Meetup — {{city}}",
    date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
    messageId: "<meetup-2026@effect.website>",
    text: Markdown.encodeString(body),
    html: `<p><img src="cid:effect-mark@effect.website" width="24" alt="Effect"></p>\n${
      Convert.markdownToHtml(body, { styled: true })
    }`,
    inline: [{ cid: "effect-mark@effect.website", contentType: "image/png", bytes: logo, filename: "effect-mark.png" }],
    attachments: [
      {
        filename: "why-effect.docx",
        contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        bytes: doc
      }
    ]
  })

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
