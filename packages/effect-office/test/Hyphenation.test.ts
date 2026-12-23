import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Hyphenation from "../src/Hyphenation.ts"
import { addSoftHyphens } from "../src/internal/softHyphens.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Pdf from "../src/Pdf.ts"

/** Divides every word after each letter, so tests do not depend on a language. */
const everywhere: Hyphenation.Hyphenator = (word) => Array.from(word)

/** What `text` becomes, with the places it may divide shown as `|`. */
const divided = (text: string, hyphenate: Hyphenation.Hyphenator = Hyphenation.english) =>
  Str.replace(/\u00ad/g, "|")(addSoftHyphens([{ text, hyphenate }])[0]!)

const linesOf = (text: Pdf.Content, options: Parameters<Pdf.TextMetrics["layout"]>[1]) =>
  Arr.map(Pdf.standardTextMetrics.layout(text, options).lines, (line) => line.text)

/** The text of every line of a document, a page after another. */
const pageLines = (doc: Pdf.Document) =>
  Effect.map(
    Pdf.textContent(doc),
    (pages) => Arr.map(pages, (page) => Arr.map(page.lines, (line) => line.text))
  )

const flowLines = (blocks: ReadonlyArray<Pdf.Block>, options: Pdf.FlowOptions) =>
  Pdf.empty.pipe(Pdf.appendFlow(blocks, options), Effect.flatMap(pageLines))

const endsInHyphen = (lines: ReadonlyArray<string>) => Arr.some(lines, Str.endsWith("-"))

describe("Hyphenation", () => {
  it("follows the patterns, then the list of exceptions", () => {
    assert.deepStrictEqual(Hyphenation.english("hyphenation"), ["hy", "phen", "ation"])
    assert.deepStrictEqual(Hyphenation.english("Associate"), ["As", "so", "ciate"])
    assert.deepStrictEqual(Hyphenation.english("present"), ["present"])
  })

  it("leaves the fewest letters asked for on each side", () => {
    const word = (leftMin?: number, rightMin?: number) =>
      Hyphenation.fromPatterns({ patterns: "1a 1b 1c 1d 1e 1f", leftMin, rightMin })("abcdef")
    assert.deepStrictEqual(word(), ["ab", "c", "def"])
    assert.deepStrictEqual(word(1, 1), ["a", "b", "c", "d", "e", "f"])
    assert.deepStrictEqual(word(4, 3), ["abcdef"])
  })
})

describe("the words that are hyphenated", () => {
  it("divides words next to punctuation and around apostrophes and dashes", () => {
    assert.strictEqual(divided("(documentation),"), "(doc|u|men|ta|tion),")
    assert.strictEqual(divided("hospital\u2019s"), "hos|pi|tal\u2019s")
    assert.strictEqual(divided("medication\u2014administration"), "med|ica|tion\u2014ad|min|is|tra|tion")
  })

  it("leaves addresses, numbers, abbreviations and words with hyphens whole", () => {
    for (
      const text of [
        "https://example.com/documentation",
        "documentation@example.com",
        "documentation.pdf",
        "version2documentation",
        "HOSPITALIZATION",
        "JavaScript",
        "re-documentation",
        "documen\u00adtation"
      ]
    ) assert.strictEqual(addSoftHyphens([{ text, hyphenate: Hyphenation.english }])[0], text)
  })

  it("divides a word that goes over several parts as one", () => {
    const parts = addSoftHyphens([
      { text: "a docu", hyphenate: Hyphenation.english },
      { text: "mentation", hyphenate: undefined },
      { text: " documentation", hyphenate: undefined }
    ])
    assert.deepStrictEqual(parts, ["a doc\u00adu\u00ad", "men\u00adta\u00adtion", " documentation"])
  })

  it("refuses a hyphenator that changes the word", () => {
    const result = Result.try(() => divided("colour", () => ["col", "or"]))
    assert.isTrue(Result.isFailure(result) && result.failure instanceof OfficeError)
  })
})

describe("hyphenated PDF text", () => {
  it("breaks lines in words only when asked to", () => {
    const text = "Read the documentation"
    assert.deepStrictEqual(linesOf(text, { width: 75 }), ["Read the", "documentation"])
    assert.deepStrictEqual(linesOf(text, { width: 75, hyphenate: Hyphenation.english }), [
      "Read the docu-",
      "mentation"
    ])
  })

  it("lets a span turn it off", () => {
    const text = ["Read the ", Pdf.span("documentation", { hyphenate: false })]
    assert.deepStrictEqual(linesOf(text, { width: 75, hyphenate: Hyphenation.english }), [
      "Read the",
      "documentation"
    ])
  })

  it("capitalizes only the start of a hyphenated word", () => {
    const options = { width: 500, hyphenate: everywhere, textTransform: "capitalize" } as const
    assert.deepStrictEqual(linesOf("night shift", options), ["Night Shift"])
  })

  it.effect("hyphenates every kind of block in a flow but not headings", () =>
    Effect.gen(function*() {
      const word = "documentation"
      const hyphenated = yield* Effect.forEach([
        Pdf.paragraph(word),
        Pdf.bullets([word]),
        Pdf.table([[word]]),
        Pdf.table([[Pdf.cell(word)]]),
        Pdf.box([Pdf.paragraph(word)]),
        Pdf.heading(1, word),
        Pdf.title(word),
        Pdf.paragraph(word, { hyphenate: false })
      ], (block) =>
        flowLines([block], { width: 200, height: 400, margin: 75, hyphenate: Hyphenation.english }).pipe(
          Effect.map((pages) => endsInHyphen(Arr.flatten(pages)))
        ), { concurrency: 1 })
      assert.deepStrictEqual(hyphenated, [true, true, true, true, true, false, false, false])
    }))

  it.effect("keeps every letter of a word that divides between pages", () =>
    Effect.gen(function*() {
      const word = "abcdefghijklmnopqrstuvwxyz"
      const pages = yield* flowLines(
        [Pdf.paragraph(Arr.join(Arr.makeBy(12, () => word), " "))],
        { width: 160, height: 120, margin: 30, hyphenate: everywhere }
      )
      assert.isTrue(pages.length > 1 && endsInHyphen(Arr.map(pages, (lines) => lines[lines.length - 1]!)))
      const letters = Arr.join(Arr.flatten(pages), "").replace(/[^a-z]/g, "")
      assert.strictEqual(letters, Str.repeat(12)(word))
    }))

  it.effect("hyphenates a converted document but not its headings and code", () =>
    Effect.gen(function*() {
      const words = Arr.join(Arr.makeBy(40, () => "documentation"), " ")
      const hyphenated = yield* Effect.forEach([
        `<p>${words}</p>`,
        `<h1>${words}</h1><h2>${words}</h2><h3>${words}</h3>`,
        `<p><code>${words}</code></p><pre>${words}</pre>`
      ], (html) =>
        pageLines(Convert.htmlToPdf(html, { hyphenate: Hyphenation.english })).pipe(
          Effect.map((pages) => endsInHyphen(Arr.flatten(pages)))
        ), { concurrency: 1 })
      assert.deepStrictEqual(hyphenated, [true, false, false])
    }))
})
