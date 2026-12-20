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
    const docxBytes = fs.readFileSync(`${import.meta.dirname}/../../../examples/why-effect.docx`)
    const doc = yield* Docx.decode(new Uint8Array(docxBytes))
    const book = Convert.docxToEpub(doc)
    assert.isAbove(book.assets.length, 0)
    const bookBytes = yield* Epub.encode(book)
    const decodedBook = yield* Epub.decode(bookBytes)
    assert.strictEqual(decodedBook.assets.length, book.assets.length)
  }))

it.effect("supports hierarchical TOC, EPUB 2 toc.ncx, cover image, stylesheets, fonts, and full Dublin Core metadata", () =>
  Effect.gen(function*() {
    const coverPng = new Uint8Array([
      0x89,
      0x50,
      0x4e,
      0x47,
      0x0d,
      0x0a,
      0x1a,
      0x0a,
      0x00,
      0x00,
      0x00,
      0x0d,
      0x49,
      0x48,
      0x44,
      0x52,
      0x00,
      0x00,
      0x00,
      0x04,
      0x00,
      0x00,
      0x00,
      0x06
    ])
    const fakeWoff2 = new Uint8Array([0x77, 0x4f, 0x46, 0x32, 0x00, 0x01])
    const book = Epub.empty.pipe(
      Epub.setMetadata({
        title: "Deep Effect",
        author: "Ada Lovelace",
        identifier: "urn:isbn:9780000000001",
        publisher: "Effect Press",
        description: "A guide to Effect.",
        subjects: ["TypeScript", "Functional Programming"],
        rights: "MIT",
        date: "2026-06-01"
      }),
      Epub.setCover(coverPng),
      Epub.addStylesheet("body { font-family: serif; }"),
      Epub.addFont(fakeWoff2, "inter.woff2"),
      Epub.append([
        Epub.chapter("Part I", "<h1>Part I</h1>", "part-1", [
          Epub.chapter("Chapter 1", "<p>Fibers</p>", "ch-1"),
          Epub.chapter("Chapter 2", "<p>Streams</p>", "ch-2")
        ]),
        Epub.chapter("Appendix", "<p>Notes</p>", "app-1")
      ])
    )
    const bytes = yield* Epub.encode(book)

    // Verify toc.ncx and chapter stylesheet link exist inside archive
    const entries = yield* Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.mapEffect((entry) =>
        Stream.runCollect(entry.body).pipe(
          Effect.map((chunks) => {
            const total = Arr.reduce(chunks, 0, (s, c) => s + c.length)
            const buf = new Uint8Array(total)
            let off = 0
            for (const c of chunks) {
              buf.set(c, off)
              off += c.length
            }
            return [entry.header.path, buf] as const
          })
        )
      ),
      Stream.runCollect
    )
    const byPath = new Map(entries)
    assert.isTrue(byPath.has("OEBPS/toc.ncx"))
    assert.include(new TextDecoder().decode(byPath.get("OEBPS/toc.ncx")!), "<navPoint")
    assert.include(new TextDecoder().decode(byPath.get("OEBPS/chapter-1.xhtml")!), "styles/book.css")

    const reopened = yield* Epub.decode(bytes)
    assert.strictEqual(reopened.metadata.publisher, "Effect Press")
    assert.strictEqual(reopened.metadata.description, "A guide to Effect.")
    assert.deepStrictEqual(reopened.metadata.subjects, ["TypeScript", "Functional Programming"])
    assert.strictEqual(reopened.metadata.rights, "MIT")
    assert.strictEqual(reopened.metadata.date, "2026-06-01")
    assert.strictEqual(reopened.chapters.length, 2)
    assert.strictEqual(reopened.chapters[0]?.children?.length, 2)
    assert.strictEqual(reopened.chapters[0]?.children?.[1]?.title, "Chapter 2")
    const cov = Epub.cover(reopened)
    assert.isDefined(cov)
    assert.deepStrictEqual(cov!.bytes, coverPng)
    assert.isTrue(reopened.assets.some((a) => a.path === "fonts/inter.woff2" && a.mediaType === "font/woff2"))
  }))
