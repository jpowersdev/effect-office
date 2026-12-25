import { assert, describe, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import { Buffer } from "node:buffer"
import * as Odp from "../src/Odp.ts"

const onePixelPng = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC",
  "base64"
)

describe("Odp.svg", () => {
  it.effect("draws title, body, filled text boxes, images, and tables as an SVG document", () =>
    Effect.gen(function*() {
      const deck = Odp.empty.pipe(
        Odp.append([
          Odp.slide({
            title: "Launch Plan",
            body: ["Step one", "Step two"],
            shapes: [
              Odp.textBox({ x: 2, y: 12, width: 10, height: 3, fill: "2255AA" }, ["Callout"]),
              Odp.image(onePixelPng, { x: 14, y: 12, width: 4, height: 3 }),
              Odp.table({ x: 2, y: 16, width: 12, height: 3 }, [["A", "B"], ["1", "2"]])
            ]
          })
        ])
      )
      const [slide] = Odp.nodes(deck)
      const drawn = yield* Odp.svg(deck, slide!)
      assert.deepStrictEqual(drawn.problems, [])
      assert.isTrue(drawn.svg.startsWith(`<svg xmlns="http://www.w3.org/2000/svg"`))
      assert.isAbove(drawn.width, 0)
      assert.isAbove(drawn.height, 0)
      assert.include(drawn.svg, `fill="#2255aa"`)
      assert.include(drawn.svg, `href="data:image/png;base64,${onePixelPng.toString("base64")}"`)
      assert.include(drawn.svg, `<path `)
    }))

  it.effect("fails with NotFound for a slide not in the presentation", () =>
    Effect.gen(function*() {
      const other = Odp.empty.pipe(Odp.append([Odp.slide({ title: "Elsewhere" })]))
      const [slide] = Odp.nodes(other)
      const err = yield* Odp.empty.pipe(Odp.svg(slide!), Effect.flip)
      assert.strictEqual(err.reason._tag, "NotFound")
    }))

  it.effect("round-trips through encode/decode and draws cleanly", () =>
    Effect.gen(function*() {
      const deck = Odp.empty.pipe(
        Odp.append([Odp.slide({ title: "Round Trip", body: ["Works"] })])
      )
      const bytes = yield* Odp.encode(deck)
      const decoded = yield* Odp.decode(bytes)
      const drawn = yield* Odp.svg(decoded, Odp.nodes(decoded)[0]!)
      assert.deepStrictEqual(drawn.problems, [])
      assert.include(drawn.svg, "<path ")
    }))
})
