import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Pdf from "../src/Pdf.ts"

it.effect("generates, decodes, duplicates, removes, and merges PDF pages", () =>
  Effect.gen(function*() {
    const first = Pdf.empty.pipe(
      Pdf.setMetadata({ title: "Part One", author: "Tester" }),
      Pdf.append([
        Pdf.page([
          Pdf.title("Page 1"),
          Pdf.paragraph("Hello from Effect PDF."),
          Pdf.table([["Key", "Value"], ["Mode", "Immutable"]], { header: true })
        ]),
        Pdf.page([Pdf.title("Page 2 — drop me")])
      ])
    )
    const firstBytes = yield* Pdf.encode(first)
    assert.strictEqual(new TextDecoder().decode(firstBytes.subarray(0, 5)), "%PDF-")

    const decoded = yield* Pdf.decode(firstBytes)
    assert.strictEqual(Pdf.pages(decoded).length, 2)
    assert.strictEqual(decoded.metadata.title, "Part One")

    // Keep page 0, drop page 1, and append a new page
    const edited = decoded.pipe(
      Pdf.flatMap((page) => page.index === 0 ? [page] : []),
      Pdf.append([Pdf.page([Pdf.title("Inserted Page")], { width: 595, height: 842 })])
    )
    const merged = Pdf.merge([edited, decoded])
    const saved = yield* Pdf.encode(merged)
    const reopened = yield* Pdf.decode(saved)
    assert.deepStrictEqual(
      reopened.pipe(Pdf.pages, Arr.map((p) => [p.width, p.height])),
      [[612, 792], [595, 842], [612, 792], [612, 792]]
    )
  }))

it.effect("rejects non-PDF bytes", () =>
  Effect.gen(function*() {
    const error = yield* Effect.flip(Pdf.decode(new TextEncoder().encode("not a pdf")))
    assert.strictEqual(error.reason._tag, "Unsupported")
  }))
