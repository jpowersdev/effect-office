import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Vcard } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const draft = Vcard.empty.pipe(
  Vcard.append([
    Vcard.contact({
      uid: "urn:uuid:11111111-2222-3333-4444-555555555555",
      fullName: "Ada Lovelace",
      givenName: "Ada",
      familyName: "Lovelace",
      organization: "Effect Community",
      title: "Staff Fiber Wrangler",
      emails: [{ value: "ada@example.com", type: "work" }],
      phones: [{ value: "+1-555-0100", type: "cell" }],
      addresses: [{
        street: "100 Functional Way",
        city: "San Francisco",
        region: "CA",
        postalCode: "94105",
        country: "USA",
        type: "work"
      }],
      birthday: "1815-12-10",
      categories: ["effect", "typescript"],
      geo: { latitude: 37.7897, longitude: -122.3972 },
      url: "https://effect.website",
      note: "Prefers typed errors over try/catch."
    }),
    Vcard.contact({ fullName: "Test Contact" })
  ])
)

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const bytes = yield* Vcard.encode(draft)

  const received = yield* Vcard.decode(bytes)
  const book = received.pipe(
    Vcard.flatMap((entry) => entry.fullName === "Test Contact" ? [] : [entry]),
    Vcard.normalizeVersion("4.0")
  )
  const edited = yield* Vcard.encode(book)
  yield* fs.writeFile(`${import.meta.dirname}/contact.vcf`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
