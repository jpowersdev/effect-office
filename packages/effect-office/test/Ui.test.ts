import { assert, describe, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import { Locator, Scene } from "effect/ui/testing"
import * as Document from "../src/Document.ts"
import * as Odp from "../src/Odp.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Ui from "../src/ui.ts"

describe("ui", () => {
  describe("isSafeUrl", () => {
    it("allows safe web, mailto, relative, and image data URLs", () => {
      assert.isTrue(Ui.isSafeUrl("https://example.com/doc"))
      assert.isTrue(Ui.isSafeUrl("http://example.com"))
      assert.isTrue(Ui.isSafeUrl("mailto:hi@example.com"))
      assert.isTrue(Ui.isSafeUrl("/docs/intro"))
      assert.isTrue(Ui.isSafeUrl("#section-1"))
      assert.isTrue(Ui.isSafeUrl("data:image/png;base64,AAAA"))
    })

    it("rejects javascript, protocol-relative, and non-image data URLs", () => {
      assert.isFalse(Ui.isSafeUrl("javascript:alert(1)"))
      assert.isFalse(Ui.isSafeUrl("java\tscript:alert(1)"))
      assert.isFalse(Ui.isSafeUrl("//evil.example/x"))
      assert.isFalse(Ui.isSafeUrl("data:text/html,<script>alert(1)</script>"))
    })
  })

  describe("ProseViewer", () => {
    it.effect("renders document blocks, tables, footnotes, metadata, and handles outline and link events", () =>
      Effect.gen(function*() {
        const doc = Document.make(
          [
            Document.heading(1, "Overview"),
            Document.paragraph([
              Document.text("Read "),
              Document.link("the guide", "https://example.com"),
              Document.text(" or "),
              Document.link("blocked", "javascript:alert(1)"),
              Document.footnote("First note.")
            ]),
            Document.heading(2, "Details"),
            Document.codeBlock("const x = 1", "ts"),
            Document.list([[Document.paragraph("Done")], [Document.paragraph("Todo")]], { checked: [true, false] }),
            Document.table(["A", "B"], [["1", "2"]])
          ],
          { title: "Spec", author: "Ada" }
        )

        const s = yield* Scene.make(Ui.ProseViewer, {
          document: doc,
          showOutline: true,
          showMetadata: true
        })

        s.expect(Locator.attr("data-office-meta", "title")).toHaveText("Spec")
        s.expect(Locator.tag("h1")).toExist()
        s.expect(Locator.tag("pre")).toExist()
        s.expect(Locator.tag("table")).toExist()
        s.expect(Locator.attr("data-office-footnotes", "true")).toExist()
        s.expect(Locator.attr("data-office-unsafe-link", "true")).toHaveText("blocked")

        s.click(Locator.and(Locator.tag("button"), Locator.text("Details")))
          .emitted(Ui.ProseViewerEvents.SelectedHeading({
            id: "heading-2-details",
            text: "Details",
            level: 2
          }))
          .expect(Locator.attr("aria-current", "location")).toHaveText("Details")

        s.click(Locator.text("the guide"))
          .emitted(Ui.ProseViewerEvents.ClickedLink({ url: "https://example.com" }))
        assert.isTrue(s.defaultPrevented)
      }).pipe(Effect.scoped))
  })

  describe("SlideViewer", () => {
    it.effect("renders PPTX slides as SVG nodes and navigates with buttons, thumbnails, and speaker notes", () =>
      Effect.gen(function*() {
        const deck = Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Blank", { notes: "Welcome everyone" }),
            Pptx.slide("Blank", {})
          ])
        )
        const slides = yield* Ui.slidesFromPptx(deck)
        assert.strictEqual(slides.length, 2)

        const s = yield* Scene.make(Ui.SlideViewer, {
          slides,
          showThumbnails: true
        })

        s.expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("1 / 2")
        s.expect(Locator.tag("svg")).toExist()
        s.expect(Locator.attr("data-office-slide-notes", "true")).toBeAbsent()

        s.click("Show notes")
          .expect(Locator.attr("data-office-slide-notes", "true")).toHaveText("Welcome everyone")

        s.click("Next")
          .emitted(Ui.SlideViewerEvents.ChangedSlide({ index: 1 }))
          .expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("2 / 2")

        s.click("Slide 1")
          .emitted(Ui.SlideViewerEvents.ChangedSlide({ index: 0 }))
          .expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("1 / 2")
      }).pipe(Effect.scoped))

    it.effect("renders ODP slides and sanitizes unsafe SVG scripts and attributes", () =>
      Effect.gen(function*() {
        const deck = Odp.empty.pipe(
          Odp.append([Odp.slide({ title: "Intro", notes: "ODP notes" })])
        )
        const slides = yield* Ui.slidesFromOdp(deck)
        assert.strictEqual(slides.length, 1)
        assert.strictEqual(slides[0]!.notes, "ODP notes")

        const s = yield* Scene.make(Ui.SlideViewer, {
          slides: [
            {
              svg:
                `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50"><script>alert(1)</script><rect onclick="evil()" width="10" height="10"/></svg>`,
              width: 100,
              height: 50
            }
          ]
        })

        s.expect(Locator.tag("svg")).toExist()
        s.expect(Locator.tag("rect")).toExist()
        s.expect(Locator.tag("script")).toBeAbsent()
      }).pipe(Effect.scoped))

    it.effect("handles empty slide decks gracefully", () =>
      Effect.gen(function*() {
        const s = yield* Scene.make(Ui.SlideViewer, { slides: [] })
        s.expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("0 / 0")
        s.expect(Locator.attr("data-office-slide-empty", "true")).toHaveText("No slides")
      }).pipe(Effect.scoped))
  })
})
