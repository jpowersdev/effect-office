import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Pptx } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const cornerLogo = (mark: Uint8Array) => Pptx.image(mark, { x: 12.2, y: 6.68, width: 0.38, alt: "Effect" })

const buildDraft = (mark: Uint8Array) =>
  Pptx.empty.pipe(
    Pptx.setMetadata({ title: "effect/ui Overview", author: "Effect Team" }),
    Pptx.append([
      Pptx.slide("Title Slide", {
        title: "   effect/ui",
        body: ["Pure components, typed commands, and zero {{legacy}}"],
        notes: "Welcome everyone! Today we're walking through effect/ui's pure component model.",
        transition: { kind: "fade", speed: "fast" },
        shapes: [Pptx.image(mark, { x: 5.08, y: 2.6, width: 0.62, alt: "Effect" })]
      }),
      Pptx.slide("Title and Content", {
        title: "A component is a value",
        body: [
          "Schemas for props, model, messages, and events",
          ["init, update, and view are ", Pptx.text("pure functions", { bold: true, color: "0F766E" })],
          "Side effects are Commands run inside the component’s Scope"
        ],
        notes: "Emphasize that view is pure and commands run inside the component's Scope.",
        transition: { kind: "fade", speed: "fast" },
        shapes: [
          Pptx.textBox({
            x: 0.75,
            y: 5.2,
            width: 11.83,
            height: 0.95,
            fill: "F3F4F6",
            border: { color: "E5E7EB", width: 1 },
            rounded: true,
            valign: "middle",
            padding: 0.2
          }, [
            Pptx.text("h.isRunning(SaveTodo) tracks in-flight commands—no manual loading flags.", {
              font: "Courier New",
              size: 14,
              color: "0F766E"
            })
          ]),
          cornerLogo(mark)
        ]
      }),
      Pptx.slide("Title and Content", {
        title: "Bring your own Host",
        body: [
          "Diffing stops at child boundaries; dirty instances flush parents-first",
          "The renderer only talks to Renderer.Host—swapping targets is a Layer swap",
          "Ships with effect/ui/html for the DOM and effect/ui/testing without jsdom"
        ],
        notes: "Highlight Layer swapping for deterministic testing without jsdom.",
        shapes: [cornerLogo(mark)]
      }),
      Pptx.slide("Title Only", { title: "Draft: live demo" })
    ])
  )

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const mark = yield* fs.readFile(`${import.meta.dirname}/effect-mark.png`)
  const bytes = yield* Pptx.encode(buildDraft(mark))

  const received = yield* Pptx.decode(bytes)
  const deck = received.pipe(
    Pptx.replaceText("{{legacy}}", "dependency arrays"),
    Pptx.flatMap((slide) =>
      slide.title === "Draft: live demo"
        ? [
          Pptx.slide("Title and Content", {
            title: "Try it out",
            body: [
              Pptx.text("import { Component, Command, Renderer } from \"effect/ui\"", {
                font: "Courier New",
                color: "0F766E"
              }),
              "MessageLog.memory() in dev, zero-cost noop in prod"
            ],
            shapes: [cornerLogo(mark)]
          })
        ]
        : [slide]
    )
  )
  const edited = yield* Pptx.encode(deck)
  yield* fs.writeFile(`${import.meta.dirname}/effect-ui.pptx`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
