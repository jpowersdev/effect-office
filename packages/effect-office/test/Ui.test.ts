import { assert, describe, it } from "@effect/vitest"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Schema from "effect/Schema"
import * as Component from "effect/ui/Component"
import { Locator, Play, TestHost } from "effect/ui/testing"
import * as UiSchema from "effect/ui/UiSchema"
import * as Document from "../src/Document.ts"
import * as Eml from "../src/Eml.ts"
import * as Ical from "../src/Ical.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Ui from "../src/ui.ts"
import * as Vcard from "../src/Vcard.ts"
import * as Xlsx from "../src/Xlsx.ts"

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

  describe("ProseViewer (built on Prose parts)", () => {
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

        const play = yield* Play.make(Ui.ProseViewer, {
          document: doc,
          showOutline: true,
          showMetadata: true
        })

        yield* play.expect(Locator.attr("data-office-meta", "title")).toHaveText("Spec")
        yield* play.expect(Locator.tag("h1")).toExist()
        yield* play.expect(Locator.tag("pre")).toExist()
        yield* play.expect(Locator.tag("table")).toExist()
        yield* play.expect(Locator.attr("data-office-footnotes", "true")).toExist()
        yield* play.expect(Locator.attr("data-office-unsafe-link", "true")).toHaveText("blocked")

        yield* play.click(Locator.and(Locator.tag("button"), Locator.text("Details")))
        yield* play.expect(Locator.attr("aria-current", "location")).toHaveText("Details")

        yield* play.click(Locator.text("the guide"))
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })

  describe("SlideViewer (built on SlideDeck parts)", () => {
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

        const play = yield* Play.make(Ui.SlideViewer, {
          slides,
          showThumbnails: true
        })

        yield* play.expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("1 / 2")
        yield* play.expect(Locator.tag("svg")).toExist()
        yield* play.expect(Locator.attr("data-office-slide-notes", "true")).toBeAbsent()

        yield* play.click("Show notes")
        yield* play.expect(Locator.attr("data-office-slide-notes", "true")).toHaveText("Welcome everyone")

        yield* play.click("Next")
        yield* play.expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("2 / 2")

        yield* play.click("Slide 1")
        yield* play.expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("1 / 2")
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))

    it.effect("renders ODP slides and sanitizes unsafe SVG scripts and attributes", () =>
      Effect.gen(function*() {
        const deck = Odp.empty.pipe(
          Odp.append([Odp.slide({ title: "Intro", notes: "ODP notes" })])
        )
        const slides = yield* Ui.slidesFromOdp(deck)
        assert.strictEqual(slides.length, 1)
        assert.strictEqual(slides[0]!.notes, "ODP notes")

        const play = yield* Play.make(Ui.SlideViewer, {
          slides: [
            {
              svg:
                `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50"><script>alert(1)</script><rect onclick="evil()" width="10" height="10"/></svg>`,
              width: 100,
              height: 50
            }
          ]
        })

        yield* play.expect(Locator.tag("svg")).toExist()
        yield* play.expect(Locator.tag("rect")).toExist()
        yield* play.expect(Locator.tag("script")).toBeAbsent()
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))

    it.effect("handles empty slide decks gracefully", () =>
      Effect.gen(function*() {
        const play = yield* Play.make(Ui.SlideViewer, { slides: [] })
        yield* play.expect(Locator.attr("data-office-slide-counter", "true")).toHaveText("0 / 0")
        yield* play.expect(Locator.attr("data-office-slide-empty", "true")).toHaveText("No slides")
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })

  describe("WorkbookViewer (built on Workbook parts)", () => {
    it.effect("renders XLSX and ODS sheets, formula bar, and switches sheets", () =>
      Effect.gen(function*() {
        const wb = Xlsx.empty.pipe(
          Xlsx.addSheet("Sales", [
            ["Item", "Qty"],
            ["Widget", Xlsx.formula("SUM(1,2)")]
          ]),
          Xlsx.addSheet("Notes", [["Hello"]])
        )
        const sheets = Ui.sheetsFromXlsx(wb)
        assert.strictEqual(sheets.length, 2)

        const ods = Ods.empty.pipe(
          Ods.addSheet("Budget", [["Q1", 100]])
        )
        const odsSheets = Ui.sheetsFromOds(ods)
        assert.strictEqual(odsSheets.length, 1)
        assert.strictEqual(odsSheets[0]!.name, "Budget")

        const play = yield* Play.make(Ui.WorkbookViewer, { sheets })
        yield* play.expect(Locator.attr("role", "grid")).toExist()
        yield* play.click(Locator.and(Locator.tag("td"), Locator.text("Widget")))
        yield* play.expect(Locator.attr("data-office-cell-address", "true")).toHaveText("A2")

        yield* play.click(Locator.and(Locator.tag("button"), Locator.text("Notes")))
        yield* play.expect(Locator.and(Locator.tag("td"), Locator.text("Hello"))).toExist()
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })

  describe("EmailViewer (built on Mailbox parts)", () => {
    it.effect("renders EML/Mbox messages with safe HTML bodies and attachments", () =>
      Effect.gen(function*() {
        const msg1 = Eml.make({
          from: "ada@example.com",
          to: "grace@example.com",
          subject: "Kickoff",
          html: `<p>See <a href="https://example.com">notes</a></p>`,
          attachments: [
            { filename: "spec.pdf", contentType: "application/pdf", bytes: new Uint8Array([1, 2, 3]) }
          ]
        })
        const msg2 = Eml.make({
          from: "grace@example.com",
          to: "ada@example.com",
          subject: "Follow-up",
          text: "Sounds good!"
        })
        const messages = Ui.emailsFromMbox([msg1, msg2])
        assert.strictEqual(messages.length, 2)

        const play = yield* Play.make(Ui.EmailViewer, { messages })
        yield* play.expect(Locator.attr("data-office-email-subject", "true")).toHaveText("Kickoff")
        yield* play.click(Locator.text("notes"))
        yield* play.click(Locator.text("spec.pdf (3 B)"))

        yield* play.click(Locator.and(Locator.tag("button"), Locator.text("Follow-up")))
        yield* play.expect(Locator.attr("data-office-email-text", "true")).toHaveText("Sounds good!")
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })

  describe("CalendarViewer (built on Schedule parts)", () => {
    it.effect("renders iCalendar events and tasks and supports selection", () =>
      Effect.gen(function*() {
        const cal = Ical.empty.pipe(
          Ical.append([
            Ical.event({
              uid: "ev-1",
              summary: "Standup",
              start: DateTime.makeUnsafe("2026-01-10T09:00:00Z"),
              end: DateTime.makeUnsafe("2026-01-10T09:30:00Z"),
              location: "Room A"
            }),
            Ical.event({
              uid: "ev-2",
              summary: "Design Review",
              start: DateTime.makeUnsafe("2026-01-10T14:00:00Z")
            }),
            Ical.todo({
              uid: "td-1",
              summary: "Publish release"
            })
          ])
        )
        const data = Ui.calendarFromIcal(cal)
        assert.strictEqual(data.events.length, 2)
        assert.strictEqual(data.todos.length, 1)

        const play = yield* Play.make(Ui.CalendarViewer, data)
        yield* play.expect(Locator.attr("data-office-event-location", "true")).toHaveText("Room A")
        yield* play.expect(Locator.attr("data-office-calendar-todos", "true")).toExist()

        yield* play.click(Locator.and(Locator.tag("button"), Locator.text("Design Review")))
        yield* play.expect(Locator.attr("aria-current", "true")).toHaveText("Design Review")
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })

  describe("ContactViewer (built on AddressBook parts)", () => {
    it.effect("renders vCard contacts, selects entries, and handles links", () =>
      Effect.gen(function*() {
        const book = Vcard.empty.pipe(
          Vcard.append([
            Vcard.contact({
              uid: "c-1",
              fullName: "Ada Lovelace",
              title: "Mathematician",
              organization: "Analytical Engine",
              emails: [{ value: "ada@example.com", type: "WORK" }],
              phones: [{ value: "+1-555-0100", type: "CELL" }]
            }),
            Vcard.contact({
              uid: "c-2",
              fullName: "Grace Hopper",
              organization: "Compiler Lab"
            })
          ])
        )
        const contacts = Ui.contactsFromVcard(book)
        assert.strictEqual(contacts.length, 2)

        const play = yield* Play.make(Ui.ContactViewer, { contacts })
        yield* play.expect(Locator.attr("data-office-contact-name", "true")).toHaveText("Ada Lovelace")
        yield* play.expect(Locator.attr("data-office-contact-org", "true")).toHaveText("Analytical Engine")

        yield* play.click(Locator.text("ada@example.com"))

        yield* play.click(Locator.and(Locator.tag("button"), Locator.text("Grace Hopper")))
        yield* play.expect(Locator.attr("data-office-contact-org", "true")).toHaveText("Compiler Lab")
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })

  describe("opt-in editors and custom headless parts", () => {
    it.effect("forwards edited events from wrapped viewers and custom headless hosts", () =>
      Effect.gen(function*() {
        const HostMsg = UiSchema.TaggedEnum({
          Recorded: { value: Schema.String }
        })
        const Host = Component.define({
          name: "EditorHost",
          props: Schema.Struct({}),
          model: Schema.Struct({ last: Schema.String }),
          message: HostMsg
        }).make({
          init: () => ({ last: "" }),
          update: (_$, msg) => ({ last: msg.value }),
          view: (h, model) =>
            h.el("main").children(
              h.el("output").attr("data-last", "true").children(model.last),
              Ui.SlideViewer(h, {
                props: {
                  slides: [{
                    svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"/>`,
                    width: 10,
                    height: 10
                  }],
                  editableNotes: true
                },
                onEmit: (ev) => ev._tag === "EditedNotes" ? HostMsg.Recorded({ value: `notes:${ev.notes}` }) : undefined
              }),
              Ui.WorkbookViewer(h, {
                props: {
                  sheets: [{ name: "Sheet1", rows: [[{ display: "10", type: "number" }]] }],
                  editable: true
                },
                onEmit: (ev) =>
                  ev._tag === "EditedCell"
                    ? HostMsg.Recorded({ value: `cell:${ev.address}=${ev.value}` })
                    : undefined
              }),
              Ui.EmailViewer(h, {
                props: {
                  messages: [{ id: "m-1", subject: "Hello", text: "Hi" }],
                  allowReply: true
                },
                onEmit: (ev) => ev._tag === "SentReply" ? HostMsg.Recorded({ value: `reply:${ev.body}` }) : undefined
              }),
              Ui.CalendarViewer(h, {
                props: {
                  events: [],
                  todos: [{ id: "t-1", summary: "Ship 0.14.0", status: "NEEDS-ACTION" }],
                  editable: true
                },
                onEmit: (ev) =>
                  ev._tag === "ToggledTodo"
                    ? HostMsg.Recorded({ value: `todo:${ev.id}:${ev.completed}` })
                    : undefined
              }),
              Ui.ContactViewer(h, {
                props: {
                  contacts: [{ id: "c-1", fullName: "Ada", title: "Engineer", organization: "Lab" }],
                  editable: true
                },
                onEmit: (ev) =>
                  ev._tag === "EditedContact" ? HostMsg.Recorded({ value: `contact:${ev.title}` }) : undefined
              }),
              Ui.SlideDeck(h, {
                props: {
                  slides: [
                    { svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"/>`, width: 10, height: 10 },
                    { svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"/>`, width: 10, height: 10 }
                  ]
                },
                onEmit: (ev) =>
                  ev._tag === "ChangedSlide" ? HostMsg.Recorded({ value: `deck:${ev.index}` }) : undefined,
                view: (parts) =>
                  parts.root(h.el("div").attr("data-custom-deck", "true")).children(
                    parts.next(h.el("button")).children("Forward")
                  )
              })
            )
        })

        const play = yield* Play.make(Host, {})

        yield* play.click("Show notes")
        yield* play.fire(Locator.attr("data-office-slide-notes-editor", "true"), "input", { value: "Updated notes" })
        yield* play.click("Save notes")
        yield* play.expect(Locator.attr("data-last", "true")).toHaveText("notes:Updated notes")

        yield* play.click(Locator.and(Locator.tag("td"), Locator.text("10")))
        yield* play.fire(Locator.attr("data-office-cell-editor", "true"), "input", { value: "=SUM(1,2)" })
        yield* play.click("Apply")
        yield* play.expect(Locator.attr("data-last", "true")).toHaveText("cell:A1==SUM(1,2)")

        yield* play.click("Reply")
        yield* play.fire(Locator.attr("data-office-email-reply-input", "true"), "input", { value: "Thanks!" })
        yield* play.click("Send reply")
        yield* play.expect(Locator.attr("data-last", "true")).toHaveText("reply:Thanks!")

        yield* play.click(Locator.attr("data-office-todo-toggle", "t-1"))
        yield* play.expect(Locator.attr("data-last", "true")).toHaveText("todo:t-1:true")

        yield* play.click("Edit contact")
        yield* play.fire(Locator.attr("data-office-contact-edit-title", "true"), "input", { value: "Lead Engineer" })
        yield* play.click("Save contact")
        yield* play.expect(Locator.attr("data-last", "true")).toHaveText("contact:Lead Engineer")

        yield* play.click("Forward")
        yield* play.expect(Locator.attr("data-last", "true")).toHaveText("deck:1")
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })
})
