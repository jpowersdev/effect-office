import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Stream from "effect/Stream"
import * as fs from "node:fs"
import * as Convert from "../src/Convert.ts"
import * as Docx from "../src/Docx.ts"
import * as Epub from "../src/Epub.ts"
import * as Markdown from "../src/Markdown.ts"

it.effect("creates, edits, encodes, and decodes EPUB 3 with uncompressed leading mimetype", () =>
  Effect.gen(function*() {
    const book = Epub.empty.pipe(
      Epub.setMetadata({ title: "Effect Handbook", author: "Effect Team", language: "en" }),
      Epub.append([
        Epub.chapter("Introduction", "<h1>Introduction</h1><p>Welcome to <strong>Effect</strong>.</p>"),
        Epub.chapter("Draft", "<p>Drop me</p>"),
        Epub.chapter("Fibers", "<h1>Fibers</h1><p>Structured concurrency.<br>Zero leaks.</p>")
      ]),
      Epub.flatMap((ch) => ch.title === "Draft" ? [] : [ch])
    )

    const bytes = yield* Epub.encode(book)

    // Verify EPUB 3 zip requirement: first entry is `mimetype` with method Store
    const headers = yield* Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.mapEffect((entry) => Stream.runDrain(entry.body).pipe(Effect.as(entry.header))),
      Stream.runCollect
    )
    assert.strictEqual(headers[0]?.path, "mimetype")
    assert.strictEqual(headers[0]?.method, "Store")

    const reopened = yield* Epub.decode(bytes)
    assert.strictEqual(reopened.metadata.title, "Effect Handbook")
    assert.strictEqual(reopened.metadata.author, "Effect Team")
    assert.deepStrictEqual(Arr.map(reopened.chapters, (c) => c.title), ["Introduction", "Fibers"])
    assert.include(reopened.chapters[0]!.html, "<strong>Effect</strong>")
  }))

it.effect("converts Markdown and Docx to EPUB and back to Markdown and HTML", () =>
  Effect.gen(function*() {
    const md = Markdown.decodeString("# Part One\n\nFirst section.\n\n## Part Two\n\nSecond section.\n")
    const epubBytes = yield* Convert.markdownToEpub(md, { author: "Ada" }).pipe(Epub.encode)
    const reopened = yield* Epub.decode(epubBytes)
    assert.strictEqual(reopened.chapters.length, 2)
    assert.strictEqual(reopened.metadata.title, "Part One")

    const backToMd = reopened.pipe(Convert.epubToMarkdown, Markdown.encodeString)
    assert.include(backToMd, "# Part One")
    assert.include(backToMd, "---")
    assert.include(backToMd, "## Part Two")
    assert.include(Convert.epubToHtml(reopened), "<hr>")

    // Convert examples/why-effect.docx -> EPUB (with embedded PNG asset)
    const docxBytes = fs.readFileSync(`${import.meta.dirname}/../examples/why-effect.docx`)
    const doc = yield* Docx.decode(new Uint8Array(docxBytes))
    const book = Convert.docxToEpub(doc)
    assert.isAbove(book.assets.length, 0)
    const bookBytes = yield* Epub.encode(book)
    const decodedBook = yield* Epub.decode(bookBytes)
    assert.strictEqual(decodedBook.assets.length, book.assets.length)
  }))
