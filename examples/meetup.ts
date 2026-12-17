import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Ical } from "@jpowersdev/effect-office"
import { DateTime, Effect, FileSystem } from "effect"

const draft = Ical.empty.pipe(
  Ical.setName("Effect Meetup"),
  Ical.append([
    Ical.event({
      uid: "effect-days-keynote@effect.website",
      summary: "Opening Keynote: Effect 4.2",
      start: DateTime.makeUnsafe("2026-05-14T16:00:00Z"),
      end: DateTime.makeUnsafe("2026-05-14T17:00:00Z"),
      location: "Main Hall, San Francisco",
      description: "What shipped in 4.2, including effect/ui and the new encoding modules.",
      url: "https://effect.website",
      status: "CONFIRMED",
      organizer: { name: "Effect Team", email: "events@effect.website" },
      attendees: [{ name: "Ada Lovelace", email: "ada@example.com", status: "ACCEPTED" }]
    }),
    Ical.event({
      uid: "draft-lunch@effect.website",
      summary: "TBD: lunch spot",
      start: DateTime.makeUnsafe("2026-05-14T19:00:00Z")
    })
  ])
)

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const bytes = yield* Ical.encode(draft)

  // Round-trip edit: replace the placeholder event with the confirmed session
  const received = yield* Ical.decode(bytes)
  const calendar = received.pipe(
    Ical.flatMap((event) =>
      event.uid === "draft-lunch@effect.website"
        ? [
          Ical.event({
            uid: "effect-ui-workshop@effect.website",
            summary: "Hands-on: Building a Host for effect/ui",
            start: DateTime.makeUnsafe("2026-05-14T19:00:00Z"),
            end: DateTime.makeUnsafe("2026-05-14T20:30:00Z"),
            location: "Room B",
            status: "CONFIRMED"
          })
        ]
        : [event]
    )
  )
  const edited = yield* Ical.encode(calendar)
  yield* fs.writeFile(`${import.meta.dirname}/meetup.ics`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
