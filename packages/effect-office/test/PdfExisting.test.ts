import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { Buffer } from "node:buffer"
import { crc32, deflateSync } from "node:zlib"
import { decodePngForPdf } from "../src/internal/pdfObjects.ts"
import * as Pdf from "../src/Pdf.ts"

type Part = string | Uint8Array

/** A PDF of numbered objects, the first of which is the catalog, with page tree 2 and page 3. */
const file = (...objects: ReadonlyArray<ReadonlyArray<Part>>): Uint8Array => {
  let out = Buffer.from("%PDF-1.7\n")
  const offsets = objects.map((parts, i) => {
    const at = out.length
    out = Buffer.concat([
      out,
      Buffer.from(`${i + 1} 0 obj\n`),
      ...parts.map((part) => Buffer.from(part as string)),
      Buffer.from("\nendobj\n")
    ])
    return at
  })
  const rows = offsets.map((at) => `${String(at).padStart(10, "0")} 00000 n \n`).join("")
  const size = objects.length + 1
  return new Uint8Array(Buffer.concat([
    out,
    Buffer.from(
      `xref\n0 ${size}\n0000000000 65535 f \n${rows}trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${out.length}\n%%EOF`
    )
  ]))
}

const font = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>"
const catalog = ["<< /Type /Catalog /Pages 2 0 R >>"]
const hello = "BT /F1 12 Tf 60 700 Td (Hello) Tj ET"

const stream = (dict: string, data: Part, length = data.length): ReadonlyArray<Part> => [
  `<< ${dict} /Length ${length} >>\nstream\n`,
  data,
  "\nendstream"
]

const pageWith = (contents: ReadonlyArray<Part>, ...more: ReadonlyArray<ReadonlyArray<Part>>) =>
  file(
    catalog,
    [`<< /Type /Pages /Kids [3 0 R] /Count 1 >>`],
    [`<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << ${font} /XObject << /X 5 0 R >> >> >>`],
    contents,
    ...more
  )

const readText = (bytes: Uint8Array) => Effect.flatMap(Pdf.decode(bytes), Pdf.text)

// -- damaged and hostile files ---------------------------------------------------

const deflated = deflateSync(Buffer.from(hello))
const wrongChecksum = Uint8Array.from(deflated, (byte, i) => i === deflated.length - 1 ? byte ^ 0xff : byte)
const flate = "/Filter /FlateDecode"

it.effect("reads streams with stray line breaks, wrong checksums and wrong lengths", () =>
  Effect.gen(function*() {
    const contents = {
      lineBreak: stream(flate, Buffer.concat([deflated, Buffer.from("\r\n")])),
      checksum: stream(flate, wrongChecksum),
      tooShort: stream(flate, deflated, 5),
      tooLong: stream("", hello, hello.length + 200)
    }
    const read = yield* Effect.all(Arr.map(Object.values(contents), (content) => readText(pageWith(content))), {
      concurrency: 1
    })
    assert.deepStrictEqual(read, ["Hello", "Hello", "Hello", "Hello"])
  }))

it.effect("reads filters that are references to other objects", () =>
  Effect.gen(function*() {
    const text = yield* readText(pageWith(stream("/Filter 5 0 R", deflated), ["/FlateDecode"]))
    assert.strictEqual(text, "Hello")
  }))

it.effect("stops at a stream that decodes to more than the limit", () =>
  Effect.gen(function*() {
    const bomb = pageWith(stream(flate, deflateSync(Buffer.alloc(5000, 0x20))))
    const limits = { maxStreamBytes: 4096, maxPageItems: 100 }
    const error = yield* readText(bomb).pipe(Effect.provideService(Pdf.ReadLimits, limits), Effect.flip)
    assert.match(error.message, /decodes to more than 4096 bytes/)
  }))

it.effect("stops at forms that draw each other too many times", () =>
  Effect.gen(function*() {
    // Ten draws at each of twelve levels
    const form = (next: number) =>
      stream(`/Subtype /Form /Resources << /XObject << /X ${next} 0 R >> >>`, "/X Do ".repeat(10))
    const levels = Arr.makeBy(12, (i) => form(i + 6))
    const nested = pageWith(stream("", "/X Do"), ...levels, stream(`/Subtype /Form /Resources << ${font} >>`, hello))
    const limits = { maxStreamBytes: 1 << 20, maxPageItems: 500 }
    const error = yield* readText(nested).pipe(Effect.provideService(Pdf.ReadLimits, limits), Effect.flip)
    assert.match(error.message, /more than 500 characters, images and forms/)
  }))

// -- page boxes and stamps -------------------------------------------------------

/** A page that takes its boxes and rotation from the page tree. */
const inherited = (rotate: number) =>
  file(
    catalog,
    [
      `<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox 5 0 R /CropBox [30 500 430 760] /Rotate ${rotate} >>`
    ],
    [`<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << ${font} >> >>`],
    stream("", hello),
    ["[20 40 580 780]"]
  )

const footer = Pdf.stamp((page) => ({
  ops: [{ op: "text", text: `${page.width}x${page.height}`, x: 10, y: 20, size: 10 }]
}))

/** Where a text starts, from the bottom left of the page as shown. */
const place = (document: Pdf.Document, text: string) =>
  document.pipe(
    Pdf.textContent,
    Effect.map(([page]) => {
      const run = page!.runs.find((run) => run.text === text)!
      return [run.baseline[0], page!.height - run.baseline[1], run.angle].map(Math.round)
    })
  )

it.effect("keeps the boxes and rotation a page inherits", () =>
  Effect.gen(function*() {
    const document = yield* Pdf.decode(inherited(90))
    const again = yield* document.pipe(Pdf.encode, Effect.flatMap(Pdf.decode))
    for (const [page] of [Pdf.pages(document), Pdf.pages(again)]) {
      assert.deepStrictEqual([page!.width, page!.height, page!.rotation], [260, 400, 90])
    }
    const before = yield* place(document, "Hello")
    const after = yield* place(again, "Hello")
    assert.deepStrictEqual(after, before)
  }))

it.effect("stamps a page as it is shown, whatever its boxes and rotation", () =>
  Effect.gen(function*() {
    for (const [rotate, size] of [[0, "400x260"], [90, "260x400"], [180, "400x260"], [270, "260x400"]] as const) {
      const stamped = yield* Pdf.decode(inherited(rotate)).pipe(Effect.map(footer), Effect.flatMap(Pdf.encode))
      const at = yield* Effect.flatMap(Pdf.decode(stamped), (document) => place(document, size))
      assert.deepStrictEqual(at, [10, 20, 0], `rotated by ${rotate}`)
    }
  }))

it.effect("turns a stamp with a page that is rotated afterwards", () =>
  Effect.gen(function*() {
    const page = Pdf.page([], { width: 200, height: 100 })
    const document = Pdf.empty.pipe(
      Pdf.append([page]),
      footer,
      Pdf.flatMap((node) => [Pdf.rotate(node, 90)])
    )
    const at = yield* place(document, "200x100")
    assert.deepStrictEqual(at, [20, 190, -90])
  }))

it.effect("leaves pages alone when a stamp function returns nothing", () =>
  Effect.gen(function*() {
    const pages = [Pdf.page([Pdf.paragraph("One")]), Pdf.page([Pdf.paragraph("Two")])]
    const stamped = Pdf.empty.pipe(
      Pdf.append(pages),
      Pdf.stamp((page) => page.index === 0 ? undefined : { text: "Draft" })
    )
    const texts = yield* stamped.pipe(Pdf.encode, Effect.flatMap(Pdf.decode), Effect.flatMap(Pdf.extractText))
    assert.deepStrictEqual(texts, ["One", "Two\nDraft"])
  }))

// -- images ----------------------------------------------------------------------

const chunk = (type: string, data: Uint8Array) => {
  const body = Buffer.concat([Buffer.from(type), data])
  const out = Buffer.alloc(body.length + 8)
  out.writeUInt32BE(data.length, 0)
  body.copy(out, 4)
  out.writeUInt32BE(crc32(body), body.length + 4)
  return out
}

const png = (options: {
  readonly size: readonly [number, number]
  readonly depth: number
  readonly colorType: number
  readonly interlace?: boolean
  readonly extra?: ReadonlyArray<readonly [string, ReadonlyArray<number>]>
  /** Rows of packed samples, without the filter byte. */
  readonly rows: ReadonlyArray<ReadonlyArray<number>>
}) => {
  const header = Buffer.alloc(13)
  header.writeUInt32BE(options.size[0], 0)
  header.writeUInt32BE(options.size[1], 4)
  header[8] = options.depth
  header[9] = options.colorType
  header[12] = options.interlace === true ? 1 : 0
  return new Uint8Array(Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", header),
    ...(options.extra ?? []).map(([type, data]) => chunk(type, Uint8Array.from(data))),
    chunk("IDAT", deflateSync(Buffer.from(options.rows.flatMap((row) => [0, ...row])))),
    chunk("IEND", new Uint8Array())
  ]))
}

const pixels = (bytes: Uint8Array) =>
  Effect.map(decodePngForPdf(bytes), (image) => ({
    rgb: [...image.rgb],
    alpha: image.alpha === undefined ? undefined : [...image.alpha]
  }))

it.effect("reads PNG images with a palette, few or many bits, and transparent colours", () =>
  Effect.gen(function*() {
    const palette = yield* pixels(png({
      size: [3, 1],
      depth: 2,
      colorType: 3,
      extra: [["PLTE", [255, 0, 0, 0, 255, 0, 0, 0, 255]], ["tRNS", [0, 128]]],
      rows: [[0b00_01_10_00]]
    }))
    assert.deepStrictEqual(palette, { rgb: [255, 0, 0, 0, 255, 0, 0, 0, 255], alpha: [0, 128, 255] })

    const bits = yield* pixels(png({ size: [3, 1], depth: 1, colorType: 0, rows: [[0b1010_0000]] }))
    assert.deepStrictEqual(bits, { rgb: [255, 255, 255, 0, 0, 0, 255, 255, 255], alpha: undefined })

    const deep = yield* pixels(png({
      size: [2, 1],
      depth: 16,
      colorType: 2,
      extra: [["tRNS", [1, 2, 3, 4, 5, 6]]],
      rows: [[1, 2, 3, 4, 5, 6, 1, 2, 3, 4, 5, 7]]
    }))
    assert.deepStrictEqual(deep, { rgb: [1, 3, 5, 1, 3, 5], alpha: [0, 255] })
  }))

it.effect("reads interlaced PNG images", () =>
  Effect.gen(function*() {
    // The passes of a 3 by 3 image hold these pixels, in this order
    const interlaced = yield* pixels(png({
      size: [3, 3],
      depth: 8,
      colorType: 0,
      interlace: true,
      rows: [[0], [2], [20, 22], [1], [21], [10, 11, 12]]
    }))
    assert.deepStrictEqual(
      interlaced.rgb.filter((_, i) => i % 3 === 0),
      [0, 1, 2, 10, 11, 12, 20, 21, 22]
    )
  }))

it.effect("declares the colours a JPEG has", () =>
  Effect.gen(function*() {
    const jpeg = (channels: number) =>
      Uint8Array.from([
        0xff,
        0xd8,
        0xff,
        0xc0,
        0,
        8 + channels * 3,
        8,
        0,
        2,
        0,
        2,
        channels,
        ...Array(channels * 3)
          .fill(1),
        0xff,
        0xd9
      ])
    const document = Pdf.empty.pipe(
      Pdf.append([Pdf.page(Arr.map([1, 3, 4], (channels) => Pdf.image(jpeg(channels), { width: 20 })))])
    )
    const images = yield* Pdf.images(document)
    assert.deepStrictEqual(images.map((image) => image.colorSpace), ["DeviceGray", "DeviceRGB", "DeviceCMYK"])
  }))
