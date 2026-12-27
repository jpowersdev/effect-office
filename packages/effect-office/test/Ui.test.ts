import { assert, describe, it } from "@effect/vitest"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Schema from "effect/Schema"
import * as Component from "effect/ui/Component"
import { Locator, Play, Scene, TestHost } from "effect/ui/testing"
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

  describe("WorkbookViewer", () => {
    it.effect("renders XLSX and ODS sheets, formula bar, and emits selection events", () =>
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

        const s = yield* Scene.make(Ui.WorkbookViewer, { sheets })
        s.expect(Locator.attr("role", "grid")).toExist()
        s.click(Locator.and(Locator.tag("td"), Locator.text("Widget")))
          .emitted(Ui.WorkbookViewerEvents.SelectedCell({
            sheet: "Sales",
            address: "A2",
            row: 1,
            col: 0,
            display: "Widget"
          }))
        s.expect(Locator.attr("data-office-cell-address", "true")).toHaveText("A2")

        s.click(Locator.and(Locator.tag("button"), Locator.text("Notes")))
          .emitted(Ui.WorkbookViewerEvents.SelectedSheet({ index: 1, name: "Notes" }))
        s.expect(Locator.and(Locator.tag("td"), Locator.text("Hello"))).toExist()
      }).pipe(Effect.scoped))
  })

  describe("EmailViewer", () => {
    it.effect("renders EML/Mbox messages with safe HTML bodies and attachment events", () =>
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

        const s = yield* Scene.make(Ui.EmailViewer, { messages })
        s.expect(Locator.attr("data-office-email-subject", "true")).toHaveText("Kickoff")
        s.click(Locator.text("notes"))
          .emitted(Ui.EmailViewerEvents.ClickedLink({ url: "https://example.com" }))

        s.click(Locator.text("spec.pdf (3 B)"))
          .emitted(Ui.EmailViewerEvents.SelectedAttachment({
            messageIndex: 0,
            attachmentIndex: 0,
            filename: "spec.pdf"
          }))

        s.click(Locator.and(Locator.tag("button"), Locator.text("Follow-up")))
          .emitted(Ui.EmailViewerEvents.SelectedMessage({ index: 1, id: messages[1]!.id }))
        s.expect(Locator.attr("data-office-email-text", "true")).toHaveText("Sounds good!")
      }).pipe(Effect.scoped))
  })

  describe("CalendarViewer", () => {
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

        const s = yield* Scene.make(Ui.CalendarViewer, data)
        s.expect(Locator.attr("data-office-event-location", "true")).toHaveText("Room A")
        s.expect(Locator.attr("data-office-calendar-todos", "true")).toExist()

        s.click(Locator.and(Locator.tag("button"), Locator.text("Design Review")))
          .emitted(Ui.CalendarViewerEvents.SelectedEvent({ index: 1, id: "ev-2", summary: "Design Review" }))
      }).pipe(Effect.scoped))
  })

  describe("ContactViewer", () => {
    it.effect("renders vCard contacts, selects entries, and emits link events", () =>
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

        const s = yield* Scene.make(Ui.ContactViewer, { contacts })
        s.expect(Locator.attr("data-office-contact-name", "true")).toHaveText("Ada Lovelace")
        s.expect(Locator.attr("data-office-contact-org", "true")).toHaveText("Analytical Engine")

        s.click(Locator.text("ada@example.com"))
          .emitted(Ui.ContactViewerEvents.ClickedLink({ url: "mailto:ada@example.com" }))

        s.click(Locator.and(Locator.tag("button"), Locator.text("Grace Hopper")))
          .emitted(Ui.ContactViewerEvents.SelectedContact({ index: 1, id: "c-2", fullName: "Grace Hopper" }))
        s.expect(Locator.attr("data-office-contact-org", "true")).toHaveText("Compiler Lab")
      }).pipe(Effect.scoped))
  })

  describe("opt-in editors", () => {
    it.effect("edits slide notes, workbook cells, email replies, calendar todos, and contacts", () =>
      Effect.gen(function*() {
        // SlideViewer notes editor
        const slideScene = yield* Scene.make(Ui.SlideViewer, {
          slides: [{ svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"/>`, width: 10, height: 10 }],
          editableNotes: true
        })
        slideScene.click("Show notes")
          .fire(Locator.attr("data-office-slide-notes-editor", "true"), "input", { value: "Updated notes" })
          .click("Save notes")
          .emitted(Ui.SlideViewerEvents.EditedNotes({ index: 0, notes: "Updated notes" }))

        // WorkbookViewer formula bar editor
        const wbScene = yield* Scene.make(Ui.WorkbookViewer, {
          sheets: [{ name: "Sheet1", rows: [[{ display: "10", type: "number" }]] }],
          editable: true
        })
        wbScene.click(Locator.and(Locator.tag("td"), Locator.text("10")))
          .emitted(Ui.WorkbookViewerEvents.SelectedCell({
            sheet: "Sheet1",
            address: "A1",
            row: 0,
            col: 0,
            display: "10"
          }))
          .fire(Locator.attr("data-office-cell-editor", "true"), "input", { value: "=SUM(1,2)" })
          .click("Apply")
          .emitted(Ui.WorkbookViewerEvents.EditedCell({
            sheet: "Sheet1",
            address: "A1",
            row: 0,
            col: 0,
            value: "=SUM(1,2)"
          }))

        // EmailViewer reply composer
        const emailScene = yield* Scene.make(Ui.EmailViewer, {
          messages: [{ id: "m-1", subject: "Hello", text: "Hi" }],
          allowReply: true
        })
        emailScene.click("Reply")
          .fire(Locator.attr("data-office-email-reply-input", "true"), "input", { value: "Thanks!" })
          .click("Send reply")
          .emitted(Ui.EmailViewerEvents.SentReply({ messageIndex: 0, id: "m-1", body: "Thanks!" }))

        // CalendarViewer todo toggle
        const calScene = yield* Scene.make(Ui.CalendarViewer, {
          events: [],
          todos: [{ id: "t-1", summary: "Ship 0.14.0", status: "NEEDS-ACTION" }],
          editable: true
        })
        calScene.click(Locator.attr("data-office-todo-toggle", "t-1"))
          .emitted(Ui.CalendarViewerEvents.ToggledTodo({ index: 0, id: "t-1", completed: true }))

        // ContactViewer inline editor
        const contactScene = yield* Scene.make(Ui.ContactViewer, {
          contacts: [{ id: "c-1", fullName: "Ada", title: "Engineer", organization: "Lab" }],
          editable: true
        })
        contactScene.click("Edit contact")
          .fire(Locator.attr("data-office-contact-edit-title", "true"), "input", { value: "Lead Engineer" })
          .click("Save contact")
          .emitted(Ui.ContactViewerEvents.EditedContact({
            index: 0,
            id: "c-1",
            fullName: "Ada",
            title: "Lead Engineer",
            organization: "Lab",
            note: ""
          }))
      }).pipe(Effect.scoped))
  })

  describe("headless parts components", () => {
    it.effect("drives SlideDeck and Workbook with custom consumer markup via Play", () =>
      Effect.gen(function*() {
        const HostMsg = UiSchema.TaggedEnum({
          SlideChanged: { index: Schema.Finite },
          CellEdited: { address: Schema.String, value: Schema.String }
        })
        const CustomHost = Component.define({
          name: "CustomHost",
          props: Schema.Struct({}),
          model: Schema.Struct({
            lastSlide: Schema.Finite,
            lastEdit: Schema.String
          }),
          message: HostMsg
        }).make({
          init: () => ({ lastSlide: 0, lastEdit: "" }),
          update: ($, message) =>
            HostMsg.match(message, {
              SlideChanged: ({ index }) => ({ ...$.model, lastSlide: index }),
              CellEdited: ({ address, value }) => ({ ...$.model, lastEdit: `${address}=${value}` })
            }),
          view: (h, model) =>
            h.el("main").children(
              h.el("output").attr("data-last-slide", "true").children(String(model.lastSlide)),
              h.el("output").attr("data-last-edit", "true").children(model.lastEdit),
              Ui.SlideDeck(h, {
                props: {
                  slides: [
                    { svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"/>`, width: 10, height: 10 },
                    { svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"/>`, width: 10, height: 10 }
                  ]
                },
                onEmit: (ev) => ev._tag === "ChangedSlide" ? HostMsg.SlideChanged({ index: ev.index }) : undefined,
                view: (parts) =>
                  parts.root(h.el("div").attr("data-custom-deck", "true")).children(
                    parts.prev(h.el("button")).children("Back"),
                    h.el("span").attr("data-custom-counter", "true").children(`${parts.index + 1}/${parts.count}`),
                    parts.next(h.el("button")).children("Forward")
                  )
              }),
              Ui.Workbook(h, {
                props: {
                  sheets: [{ name: "Data", rows: [[{ display: "42", type: "number" }]] }]
                },
                onEmit: (ev) =>
                  ev._tag === "EditedCell"
                    ? HostMsg.CellEdited({ address: ev.address, value: ev.value })
                    : undefined,
                view: (parts) =>
                  parts.root(h.el("div").attr("data-custom-wb", "true")).children(
                    parts.cell(h.el("button").attr("data-custom-cell", "true"), 0, 0).children("42"),
                    parts.activeAddress !== undefined
                      ? h.el("div").children(
                        parts.cellInput(h.el("input").attr("data-custom-input", "true")),
                        parts.commitCell(h.el("button")).children("Save")
                      )
                      : undefined
                  )
              })
            )
        })

        const play = yield* Play.make(CustomHost, {})
        yield* play.expect(Locator.attr("data-custom-counter", "true")).toHaveText("1/2")
        yield* play.click("Forward")
        yield* play.expect(Locator.attr("data-custom-counter", "true")).toHaveText("2/2")
        yield* play.expect(Locator.attr("data-last-slide", "true")).toHaveText("1")

        yield* play.click(Locator.attr("data-custom-cell", "true"))
        yield* play.fire(Locator.attr("data-custom-input", "true"), "input", { value: "=1+1" })
        yield* play.click("Save")
        yield* play.expect(Locator.attr("data-last-edit", "true")).toHaveText("A1==1+1")
      }).pipe(Effect.provide(TestHost.layer()), Effect.scoped))
  })
})
