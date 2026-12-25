import { assert, describe, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import { Buffer } from "node:buffer"
import * as Odp from "../src/Odp.ts"

const onePixelPng = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC",
  "base64"
)

/** Rewrites `content.xml` or `styles.xml` inside an encoded ODP deck. */
const editOdp = Effect.fnUntraced(function*(
  deck: Odp.Presentation,
  edit: { readonly content?: (xml: string) => string; readonly styles?: (xml: string) => string }
) {
  const bytes = yield* Odp.encode(deck)
  const decoded = yield* Odp.decode(bytes)
  const parts = new Map(decoded.pkg.parts)
  for (const [name, fn] of [["content.xml", edit.content], ["styles.xml", edit.styles]] as const) {
    if (fn === undefined) continue
    const prev = parts.get(name)
    if (prev?.xml === undefined) continue
    const { parse, print } = yield* Effect.promise(() => import("../src/internal/xml.ts"))
    const printed = yield* print(name, prev.xml)
    const updated = yield* parse(name, new TextEncoder().encode(fn(printed)))
    parts.set(name, { ...prev, xml: updated })
  }
  return yield* Odp.encode({ ...decoded, pkg: { ...decoded.pkg, parts } }).pipe(Effect.flatMap(Odp.decode))
})

describe("Odp.svg", () => {
  it.effect("draws title and body text as glyph outlines", () =>
    Effect.gen(function*() {
      const deck = Odp.empty.pipe(
        Odp.append([Odp.slide({ title: "Launch Plan", body: ["Step one", "Step two"] })])
      )
      const drawn = yield* Odp.svg(deck, Odp.nodes(deck)[0]!)
      assert.deepStrictEqual(drawn.problems, [])
      assert.isTrue(drawn.svg.startsWith(`<svg xmlns="http://www.w3.org/2000/svg"`))
      assert.isAbove(drawn.width, 0)
      assert.isAbove(drawn.height, 0)
      assert.include(drawn.svg, "<path ")
    }))

  it.effect("draws filled text boxes, embedded images, and tables", () =>
    Effect.gen(function*() {
      const deck = Odp.empty.pipe(
        Odp.append([
          Odp.slide({
            shapes: [
              Odp.textBox({ x: 2, y: 2, width: 10, height: 3, fill: "2255AA" }, ["Callout"]),
              Odp.image(onePixelPng, { x: 14, y: 2, width: 4, height: 3 }),
              Odp.table({ x: 2, y: 8, width: 12, height: 3 }, [["A", "B"], ["1", "2"]])
            ]
          })
        ])
      )
      const drawn = yield* Odp.svg(deck, Odp.nodes(deck)[0]!)
      assert.deepStrictEqual(drawn.problems, [])
      assert.include(drawn.svg, `fill="#2255aa"`)
      assert.include(drawn.svg, `href="data:image/png;base64,${onePixelPng.toString("base64")}"`)
    }))

  it.effect("fails with NotFound for a slide not in the presentation", () =>
    Effect.gen(function*() {
      const other = Odp.empty.pipe(Odp.append([Odp.slide({ title: "Elsewhere" })]))
      const [slide] = Odp.nodes(other)
      const err = yield* Odp.empty.pipe(Odp.svg(slide!), Effect.flip)
      assert.strictEqual(err.reason._tag, "NotFound")
    }))

  it("validates registered fonts on Odp.registerFont", () => {
    assert.throws(() => Odp.empty.pipe(Odp.registerFont("BadFont", new Uint8Array([1, 2, 3, 4]))))
  })

  it.effect("reverses ODF draw:transform order to match SVG right-to-left evaluation", () =>
    Effect.gen(function*() {
      const base = Odp.empty.pipe(Odp.append([Odp.slide({})]))
      const deck = yield* editOdp(base, {
        content: (xml) =>
          xml.replace(
            "</draw:page>",
            `<draw:rect svg:x="0cm" svg:y="0cm" svg:width="2cm" svg:height="1cm" draw:transform="rotate (0.785398163) translate (10cm 5cm)"/></draw:page>`
          )
      })
      const drawn = yield* Odp.svg(deck, Odp.nodes(deck)[0]!)
      assert.deepStrictEqual(drawn.problems, [])
      assert.match(drawn.svg, /transform="translate\(283\.46\d* 141\.73\d*\) rotate\(-45\)"/)
    }))

  it.effect("reports unsupported shapes, hatch fills, and bounds hostile table/space amplification", () =>
    Effect.gen(function*() {
      const base = Odp.empty.pipe(Odp.append([Odp.slide({})]))
      const deck = yield* editOdp(base, {
        content: (xml) =>
          xml
            .replace(
              "</office:automatic-styles>",
              `<style:style style:name="hatch1" style:family="graphic"><style:graphic-properties draw:fill="hatch" draw:fill-color="#ff0000"/></style:style></office:automatic-styles>`
            )
            .replace(
              "</draw:page>",
              `<draw:rect draw:style-name="hatch1" svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"/>` +
                `<draw:caption svg:x="1cm" svg:y="4cm" svg:width="2cm" svg:height="1cm"/>` +
                `<draw:path svg:x="1cm" svg:y="6cm" svg:width="2cm" svg:height="1cm" svg:viewBox="a b c d" svg:d="M0 0L10 10"/>` +
                `<draw:frame svg:x="1cm" svg:y="8cm" svg:width="5cm" svg:height="3cm"><table:table>` +
                `<table:table-column table:number-columns-repeated="200"/>` +
                `<table:table-row table:number-rows-repeated="500"><table:table-cell table:number-columns-repeated="200"><text:p>x</text:p></table:table-cell></table:table-row>` +
                `</table:table></draw:frame></draw:page>`
            )
      })
      const drawn = yield* Odp.svg(deck, Odp.nodes(deck)[0]!)
      assert.include(drawn.problems, "a hatch fill")
      assert.include(drawn.problems, "a shape of kind draw:caption that cannot be drawn")
      assert.include(drawn.problems, "a slide with too many table cells")
      assert.notInclude(drawn.svg, "NaN")
    }))

  it.effect("honors presentation:background-objects-visible=false and keeps styles.xml/content.xml scopes separate", () =>
    Effect.gen(function*() {
      const base = Odp.empty.pipe(Odp.append([Odp.slide({})]))
      const deck = yield* editOdp(base, {
        styles: (xml) =>
          xml.replace(
            "</office:document-styles>",
            `<office:automatic-styles><style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#111111"/></style:style></office:automatic-styles>` +
              `<office:master-styles><style:master-page style:name="Default"><draw:rect draw:style-name="gr1" svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"/></style:master-page></office:master-styles></office:document-styles>`
          ),
        content: (xml) =>
          xml
            .replace(
              "</office:automatic-styles>",
              `<style:style style:name="dp1" style:family="drawing-page"><style:drawing-page-properties presentation:background-objects-visible="false"/></style:style></office:automatic-styles>`
            )
            .replace("<draw:page ", `<draw:page draw:master-page-name="Default" draw:style-name="dp1" `)
      })
      const drawn = yield* Odp.svg(deck, Odp.nodes(deck)[0]!)
      assert.notInclude(drawn.svg, `fill="#111111"`)
    }))
})
