import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Docx } from "@jpowersdev/effect-office"
import { Array as Arr, Effect, FileSystem } from "effect"

const code = (source: string) => Docx.text(source, { style: "Code" })

const buildDraft = (logo: Uint8Array) =>
  Docx.empty.pipe(
    Docx.setMetadata({ title: "Why Effect?", author: "Effect Team", subject: "Effect 4.2 Overview" }),
    Docx.setPageSetup({ size: "letter", margins: { top: 64, right: 64, bottom: 64, left: 64 } }),
    Docx.setFooter([Docx.paragraph(["Effect Office 0.2 · Page ", Docx.field("page"), " of ", Docx.field("pages")], {
      align: "right"
    })]),
    Docx.setStyle("Normal", { font: "Arial", size: 10.5, color: "1E293B", spaceAfter: 8, lineHeight: 1.3 }),
    Docx.setStyle("Title", { basedOn: "Normal", size: 24, bold: true, color: "0F172A", spaceAfter: 4 }),
    Docx.setStyle("heading 1", {
      basedOn: "Normal",
      next: "Normal",
      size: 14,
      bold: true,
      color: "0F172A",
      spaceBefore: 16,
      spaceAfter: 5,
      keepWithNext: true,
      outlineLevel: 0
    }),
    Docx.setStyle("Code Block", {
      basedOn: "Normal",
      font: "Courier New",
      size: 9.5,
      color: "0F172A",
      fill: "F8FAFC",
      indent: { left: 10, right: 10 },
      leftBorder: { color: "0F766E", width: 2, space: 8 },
      spaceBefore: 4,
      spaceAfter: 8,
      lineHeight: 1.35
    }),
    Docx.setStyle("Table Text", { basedOn: "Normal", size: 9.5, spaceBefore: 3, spaceAfter: 3 }),
    Docx.setStyle("Code", { type: "character", font: "Courier New", size: 9.5, color: "0F766E" }),
    Docx.append([
      Docx.title([Docx.image(logo, { width: 22, alt: "Effect" }), " Why Effect?"]),
      Docx.paragraph([
        "A one-page cheat sheet for {{team}}, covering ",
        code("Effect<A, E, R>"),
        " without the 20-minute talk.",
        Docx.footnote("All examples target effect@4.2+ with zero extra runtime dependencies.")
      ]),
      Docx.heading(1, "Promise vs. Effect"),
      Docx.table([
        [
          Docx.cell("Comparison", { fill: "0F172A", color: "FFFFFF", bold: true }),
          Docx.cell("Runtime semantics", { colSpan: 2, fill: "0F172A", color: "FFFFFF", bold: true })
        ],
        ["", "Promise<A>", "Effect<A, E, R>"],
        ["Errors", "unknown in catch", ["Typed union ", code("E")]],
        ["Dependencies", "Hidden imports", ["Explicit ", code("R"), " via ", code("Layer")]],
        ["Execution", "Eager", "Lazy value"],
        ["Cancellation", "Manual AbortSignal", "Structured interruption"]
      ], {
        header: true,
        headerFill: "0F172A",
        headerColor: "FFFFFF",
        stripeFill: "F8FAFC",
        widths: [108, 180, 180],
        border: { color: "CBD5E1", width: 0.5 },
        padding: { top: 4, bottom: 4, left: 6, right: 6 },
        cell: { style: "Table Text" }
      }),
      Docx.heading(1, "Retries, timeouts, and tracing"),
      Docx.paragraph(
        Arr.join([
          "const loadUser = (id: string) =>",
          "  Database.findUser(id).pipe(",
          "    Effect.retry({ times: 3 }),",
          "    Effect.timeout(\"2 seconds\"),",
          "    Effect.withSpan(\"users.load\")",
          "  )"
        ], "\n"),
        { style: "Code Block" }
      ),
      Docx.paragraph(["Ready to try it? Jump to ", Docx.link("where to start", "#start"), "."]),
      Docx.bookmark("start", [
        Docx.heading(1, "Where to start"),
        Docx.numbered([
          {
            content: ["Use ", code("Schema"), " at API and config boundaries."],
            items: [Docx.bullets(["Validate incoming payloads once", "Derive TypeScript types automatically"])]
          },
          ["Replace ", code("throw new Error(...)"), " with ", code("Data.TaggedError"), "."],
          [
            "Swap ",
            code("vi.mock"),
            " for ",
            code("Layer.succeed"),
            " in tests. See ",
            Docx.link("effect.website", "https://effect.website"),
            ".",
            Docx.comment(" Review note", "Verified for Effect 4.2", { author: "Ada" })
          ]
        ])
      ])
    ])
  )

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const logo = yield* fs.readFile(`${import.meta.dirname}/effect-mark.png`)
  const bytes = yield* Docx.encode(buildDraft(logo))

  const received = yield* Docx.decode(bytes)
  const doc = received.pipe(
    Docx.replaceText("{{team}}", "TypeScript teams"),
    Docx.flatMap((node) =>
      node.text === "Promise vs. Effect"
        ? [
          node,
          Docx.paragraph("Three type parameters replace a pile of conventions: success, failure, and requirements.")
        ]
        : [node]
    )
  )
  const edited = yield* Docx.encode(doc)
  yield* fs.writeFile(`${import.meta.dirname}/why-effect.docx`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
