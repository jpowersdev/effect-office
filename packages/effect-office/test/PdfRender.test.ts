import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import * as Stream from "effect/Stream"
import * as Bitmap from "../src/Bitmap.ts"
import { substituteFontData } from "../src/internal/render/substituteFontData.ts"
import * as Pdf from "../src/Pdf.ts"
import { type Part, pdfFile, pdfStreamText } from "./utils.ts"

type Color = readonly [r: number, g: number, b: number]

const white: Color = [255, 255, 255]
const black: Color = [0, 0, 0]
const red: Color = [255, 0, 0]
const blue: Color = [0, 0, 255]

/** A 100 × 100 page that draws `content`. Its resources can refer to `more`, which are objects 5 and up. */
const pageFile = (
  content: string,
  options?: {
    readonly resources?: string
    readonly page?: string
    readonly catalog?: string
    readonly more?: ReadonlyArray<ReadonlyArray<Part>>
  }
): Uint8Array =>
  pdfFile(
    [`<< /Type /Catalog /Pages 2 0 R ${options?.catalog ?? ""} >>`],
    ["<< /Type /Pages /Kids [3 0 R] /Count 1 >>"],
    [`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Contents 4 0 R /Resources << ${
      options?.resources ?? ""
    } >> ${options?.page ?? ""} >>`],
    pdfStreamText("", content),
    ...(options?.more ?? [])
  )

const renderFile = (bytes: Uint8Array, options?: Pdf.RenderOptions) =>
  Pdf.decode(bytes).pipe(Effect.flatMap(Pdf.renderPage(1, { dpi: 72, ...options })))

const draw = (...args: Parameters<typeof pageFile>) => renderFile(pageFile(...args))

/** Checks the colour at points measured from the top left, allowing for rounding. */
const shows = (page: Bitmap.Bitmap, ...points: ReadonlyArray<readonly [x: number, y: number, color: Color]>) => {
  for (const [x, y, color] of points) {
    const at = (y * page.width + x) * 4
    const actual = [...page.data.subarray(at, at + 3)]
    const near = Arr.every(actual, (value, i) => Math.abs(value - color[i]!) <= 2)
    assert.isTrue(near, `(${x}, ${y}) is ${actual.join(", ")} and not ${color.join(", ")}`)
  }
}

/** Checks the colours of a page once it is drawn. */
const drawn = <E>(page: Effect.Effect<Pdf.PageBitmap, E>, ...points: ReadonlyArray<readonly [number, number, Color]>) =>
  Effect.map(page, (bitmap) => shows(bitmap, ...points))

const isInked = (page: Bitmap.Bitmap, x0: number, y0: number, x1: number, y1: number): boolean => {
  for (let y = Math.floor(y0); y < y1; y++) {
    for (let x = Math.floor(x0); x < x1; x++) if (page.data[(y * page.width + x) * 4]! < 128) return true
  }
  return false
}

const form = (dict: string, content: string) =>
  pdfStreamText(`/Type /XObject /Subtype /Form /BBox [0 0 100 100] ${dict}`, content)

describe("the size of a page", () => {
  const twoTone = "1 0 0 rg 0 0 20 100 re f"

  it.effect("follows dpi, which is 150 when left out", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(pageFile(twoTone))
      const [normal, large] = [yield* Pdf.renderPage(doc, 1), yield* Pdf.renderPage(doc, 1, { dpi: 144 })]
      assert.deepStrictEqual([normal.width, normal.height], [208, 208])
      assert.deepStrictEqual([large.width, large.height], [200, 200])
      shows(large, [38, 100, red], [42, 100, white])
    }))

  it.effect("fits in a box, whatever the dpi", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(pageFile("", { page: "/CropBox [0 0 100 50]" }))
      const sizeWith = (options: Pdf.RenderOptions) =>
        doc.pipe(Pdf.renderPage(1, options), Effect.map((page) => [page.width, page.height]))
      const both = yield* sizeWith({ width: 300, height: 90 })
      assert.deepStrictEqual(both, [180, 90])
      const one = yield* sizeWith({ width: 40, dpi: 300 })
      assert.deepStrictEqual(one, [40, 20])
    }))

  it.effect("shows the crop box, turned as the page is", () =>
    Effect.gen(function*() {
      const page = yield* draw(`${twoTone} 0 0 1 rg 20 0 80 10 re f`, { page: "/CropBox [10 0 60 100] /Rotate 90" })
      assert.deepStrictEqual([page.width, page.height], [100, 50])
      shows(page, [50, 5, red], [50, 15, white], [5, 30, blue])
    }))

  it.effect("counts the user unit of oversized pages", () =>
    Effect.gen(function*() {
      const page = yield* draw(twoTone, { page: "/UserUnit 2" })
      assert.deepStrictEqual([page.width, page.height], [200, 200])
    }))

  it.effect("is limited, so that a hostile page cannot take all memory", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(
        pageFile("", { page: "/CropBox [0 0 100000 100000] /MediaBox [0 0 100000 100000]" })
      )
      const error = yield* doc.pipe(Pdf.renderPage(1), Effect.flip)
      assert.include(error.message, "lower dpi")
      assert.strictEqual((yield* Pdf.renderPage(doc, 1, { width: 50 })).width, 50)
      const none = yield* doc.pipe(Pdf.renderPage(1, { dpi: 0 }), Effect.flip)
      assert.include(none.message, "more than 0")
    }))

  it.effect("fails for a page that is not there", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(pageFile(""))
      const error = yield* doc.pipe(Pdf.renderPage(2), Effect.flip)
      assert.strictEqual(error.reason._tag, "NotFound")
    }))
})

describe("paths", () => {
  it.effect("fills and strokes in the colours of the page, over white or nothing", () =>
    Effect.gen(function*() {
      const bytes = pageFile("0 0 1 rg 10 60 30 30 re f 1 0 0 RG 4 w 60 10 m 60 90 l S")
      const page = yield* renderFile(bytes)
      shows(page, [25, 25, blue], [25, 45, white], [58, 50, red], [61, 50, red], [63, 50, white])
      const clear = yield* renderFile(bytes, { background: "transparent" })
      assert.strictEqual(clear.data[3], 0)
      assert.strictEqual(clear.data[(25 * 100 + 25) * 4 + 3], 255)
      yield* drawn(renderFile(bytes, { background: "#FF0000" }), [2, 2, red])
    }))

  it.effect("fills by either rule and clips", () =>
    Effect.gen(function*() {
      const rings = "10 10 80 80 re 30 30 40 40 re"
      yield* drawn(draw(`${rings} f`), [50, 50, black])
      yield* drawn(draw(`${rings} f*`), [50, 50, white], [20, 20, black])
      yield* drawn(draw(`${rings} W* n 0 0 50 100 re f`), [20, 50, black], [40, 50, white], [80, 50, white])
    }))

  it.effect("smooths edges", () =>
    Effect.gen(function*() {
      const page = yield* draw("10.5 0 20 100 re f")
      shows(page, [10, 50, [128, 128, 128]], [11, 50, black])
    }))

  it.effect("draws dashes and lines without a width", () =>
    Effect.gen(function*() {
      yield* drawn(draw("4 w [10 10] 0 d 0 50 m 100 50 l S"), [5, 50, black], [15, 50, white], [25, 50, black])
      const thin = yield* draw("0 w 0 50.5 m 100 50.5 l S")
      assert.isTrue(isInked(thin, 0, 47, 100, 53))
    }))
})

describe("colours and patterns", () => {
  it.effect("reads tints through their functions", () =>
    Effect.gen(function*() {
      // index counts from the top of the stack: the tint becomes the blue
      const page = yield* draw("/Spot cs 1 scn 0 0 100 100 re f", {
        resources: "/ColorSpace << /Spot [/Separation /Spot /DeviceRGB 5 0 R] >>",
        more: [pdfStreamText("/FunctionType 4 /Domain [0 1] /Range [0 1 0 1 0 1]", "{ 0 0 2 index 4 -1 roll pop }")]
      })
      shows(page, [50, 50, blue])
    }))

  it.effect("draws gradients", () =>
    Effect.gen(function*() {
      const page = yield* draw("/Fade sh", {
        resources: `/Shading << /Fade << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 100 0] /Function << 
          /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> >> >>`
      })
      shows(page, [0, 50, [254, 0, 1]], [50, 50, [126, 0, 129]], [99, 50, [1, 0, 254]])
    }))

  const tiled = (tile: string, resources = "") => ({
    resources: "/Pattern << /Tiles 5 0 R >>",
    more: [pdfStreamText(
      `/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 20 20] /XStep 20 /YStep 20 /Resources << ${resources} >>`,
      tile
    )]
  })

  it.effect("repeats tiles", () =>
    Effect.gen(function*() {
      const page = yield* draw("/Pattern cs /Tiles scn 0 0 100 100 re f", tiled("1 0 0 rg 0 0 10 10 re f"))
      shows(page, [5, 95, red], [15, 95, white], [45, 55, red], [45, 45, white])
    }))

  it.effect("stops at a tile that is filled with itself", () =>
    Effect.gen(function*() {
      const page = yield* draw(
        "/Pattern cs /Tiles scn 0 0 100 100 re f",
        tiled("0 0 10 10 re f /Pattern cs /Tiles scn 10 10 10 10 re f", "/Pattern << /Tiles 5 0 R >>")
      )
      shows(page, [5, 95, black], [15, 85, white])
    }))
})

describe("transparency", () => {
  const states = `/ExtGState << /Half << /ca 0.5 >> /Multiply << /BM /Multiply >> /Masked << /SMask << /S /Luminosity 
    /G 5 0 R >> >> >>`

  it.effect("lets what is under a shape through", () =>
    Effect.gen(function*() {
      const page = yield* draw("1 0 0 rg 0 0 100 100 re f /Half gs 0 0 1 rg 0 0 50 100 re f", { resources: states })
      shows(page, [25, 50, [128, 0, 128]], [75, 50, red])
    }))

  it.effect("blends colours", () =>
    Effect.gen(function*() {
      const page = yield* draw("1 1 0 rg 0 0 100 100 re f /Multiply gs 0 1 1 rg 0 0 50 100 re f", { resources: states })
      shows(page, [25, 50, [0, 255, 0]], [75, 50, [255, 255, 0]])
    }))

  it.effect("fades a group as a whole", () =>
    Effect.gen(function*() {
      const page = yield* draw("/Half gs /Group Do", {
        resources: `${states} /XObject << /Group 5 0 R >>`,
        more: [form("/Group << /S /Transparency >>", "1 0 0 rg 0 0 60 100 re f 0 0 1 rg 40 0 60 100 re f")]
      })
      // Where the two overlap, only the upper one counts
      shows(page, [20, 50, [255, 128, 128]], [50, 50, [128, 128, 255]], [80, 50, [128, 128, 255]])
    }))

  it.effect("lets each object of a knockout group replace the ones before", () =>
    Effect.gen(function*() {
      const page = yield* draw("/Group Do", {
        resources: "/XObject << /Group 5 0 R >>",
        more: [form(
          `/Group << /S /Transparency /K true >> /Resources << ${states.replace("/G 5 0 R", "")} >>`,
          "/Half gs 1 0 0 rg 0 0 60 100 re f 0 0 1 rg 40 0 60 100 re f"
        )]
      })
      shows(page, [20, 50, [255, 128, 128]], [50, 50, [128, 128, 255]])
    }))

  it.effect("hides what a mask is dark at", () =>
    Effect.gen(function*() {
      const page = yield* draw("/Masked gs 1 0 0 rg 0 0 100 100 re f", {
        resources: states,
        more: [form("/Group << /S /Transparency /CS /DeviceGray >>", "1 g 0 0 50 100 re f 0.5 g 50 0 20 100 re f")]
      })
      shows(page, [25, 50, red], [60, 50, [255, 128, 128]], [85, 50, white])
    }))
})

describe("text", () => {
  const font = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>"

  it.effect("puts each character where textContent finds it", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(pageFile("BT /F1 20 Tf 10 50 Td (Hi x) Tj ET", { resources: font }))
      const [text] = yield* Pdf.textContent(doc)
      const page = yield* Pdf.renderPage(doc, 1, { dpi: 144 })
      assert.deepStrictEqual(page.problems, [])
      const inked = Arr.map(
        text!.runs[0]!.glyphs,
        (glyph) => isInked(page, glyph.x * 2, glyph.y * 2, (glyph.x + glyph.width) * 2, (glyph.y + glyph.height) * 2)
      )
      assert.deepStrictEqual(inked, [true, true, true])
      const [, i, x] = text!.runs[0]!.glyphs
      assert.isFalse(isInked(page, (i!.x + i!.width) * 2 + 1, 0, x!.x * 2 - 1, 200))
      assert.isFalse(isInked(page, 0, 0, 200, text!.runs[0]!.y * 2 - 1))
    }))

  it.effect("hides text in the invisible mode and clips to text", () =>
    Effect.gen(function*() {
      const hidden = yield* draw("BT /F1 40 Tf 3 Tr 10 40 Td (H) Tj ET", { resources: font })
      assert.isFalse(isInked(hidden, 0, 0, 100, 100))
      const clipped = yield* draw("BT /F1 40 Tf 7 Tr 10 40 Td (I) Tj ET 1 0 0 rg 0 0 100 100 re f", { resources: font })
      shows(clipped, [15, 50, red], [40, 50, white])
    }))

  it.effect("reports characters that no font has", () =>
    Effect.gen(function*() {
      const page = yield* draw("BT /F1 20 Tf 10 50 Td <4E2D> Tj ET", {
        resources:
          `/Font << /F1 << /Type /Font /Subtype /Type0 /BaseFont /Song /Encoding /UniGB-UCS2-H /DescendantFonts 
          [<< /Type /Font /Subtype /CIDFontType0 /BaseFont /Song >>] >> >>`
      })
      assert.deepStrictEqual(page.problems, ["characters of the font Song, which the file does not bring"])
    }))

  it.effect("draws the signs of a Symbol font by their codes", () =>
    Effect.gen(function*() {
      const symbol = (encoding: string) =>
        draw("BT /F1 40 Tf 10 40 Td (a) Tj ET", {
          resources: `/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Symbol ${encoding} >> >>`
        })
      const byCode = yield* symbol("")
      const byName = yield* symbol("/Encoding << /Differences [97 /alpha] >>")
      assert.isTrue(isInked(byCode, 0, 0, 100, 100))
      assert.deepStrictEqual(byCode.data, byName.data)
    }))

  it.effect("draws the glyphs of Type 3 fonts", () =>
    Effect.gen(function*() {
      const page = yield* draw("1 0 0 rg BT /F1 10 Tf 20 20 Td (ab) Tj ET", {
        resources:
          `/Font << /F1 << /Type /Font /Subtype /Type3 /FontBBox [0 0 1 1] /FontMatrix [1 0 0 1 0 0] /FirstChar 97 
          /LastChar 98 /Widths [2 2] /Encoding << /Differences [97 /box /own] >> /CharProcs << /box 5 0 R /own 6 0 R >> >> >>`,
        more: [
          pdfStreamText("", "2 0 0 0 1 1 d1 0 0 1 1 re f"),
          pdfStreamText("", "2 0 d0 0 0 1 rg 0 0 1 1 re f")
        ]
      })
      shows(page, [25, 75, red], [35, 75, white], [45, 75, blue])
    }))

  describe("fonts the file does not bring", () => {
    const text = (name: string) =>
      pageFile("BT /F1 30 Tf 5 40 Td (agM) Tj ET", {
        resources: `/Font << /F1 << /Type /Font /Subtype /TrueType /BaseFont /${name} /FirstChar 77 /LastChar 77 
          /FontDescriptor << /Type /FontDescriptor /FontName /${name} /Flags 32 /MissingWidth 600 >> /Widths [600] >> >>`
      })
    const courier = Base64.decode(substituteFontData.Courier).pipe(Effect.fromResult, Effect.orDie)

    it.effect("are looked for once, with what is known of them", () =>
      Effect.gen(function*() {
        const asked: Array<Pdf.MissingFont> = []
        const doc = yield* Pdf.decode(text("Acme-BoldItalic"))
        const options = {
          dpi: 72,
          findFont: (font: Pdf.MissingFont) =>
            Effect.sync(() => {
              asked.push(font)
            }).pipe(Effect.andThen(courier))
        }
        const pages = yield* Pdf.render(doc, { ...options, pages: [1, 1] }).pipe(Stream.runCollect)
        assert.deepStrictEqual(asked, [
          { name: "Acme-BoldItalic", bold: true, italic: true, serif: false, monospace: false }
        ])
        // What was found is what is drawn
        const expected = yield* renderFile(text("Courier"))
        assert.deepStrictEqual(pages[0]!.data, expected.data)
        assert.deepStrictEqual(pages[1]!.data, expected.data)
      }))

    it.effect("are drawn in a similar one when nothing is found", () =>
      Effect.gen(function*() {
        const found = yield* renderFile(text("Acme"), { findFont: () => Effect.undefined })
        assert.deepStrictEqual(found.data, (yield* renderFile(text("Helvetica"))).data)
        assert.deepStrictEqual(found.problems, [])
      }))

    it.effect("pass on the error of a failed search, and report a file that is not a font", () =>
      Effect.gen(function*() {
        const doc = yield* Pdf.decode(text("Acme"))
        const error = yield* doc.pipe(
          Pdf.renderPage(1, { findFont: () => Effect.fail("offline" as const) }),
          Effect.flip
        )
        assert.strictEqual(error, "offline")
        const page = yield* Pdf.renderPage(doc, 1, { findFont: () => Effect.succeed(new Uint8Array([1, 2, 3])) })
        assert.deepStrictEqual(page.problems, ["the font found for Acme, which cannot be read"])
      }))
  })
})

describe("images", () => {
  const image = (dict: string, data: Part, more: ReadonlyArray<ReadonlyArray<Part>> = []) => ({
    resources: "/XObject << /Im 5 0 R >>",
    more: [pdfStreamText(`/Type /XObject /Subtype /Image ${dict}`, data), ...more]
  })
  const place = "100 0 0 100 0 0 cm /Im Do"

  it.effect("are placed with their first row on top", () =>
    Effect.gen(function*() {
      const page = yield* draw(
        place,
        image(
          "/Width 2 /Height 2 /BitsPerComponent 8 /ColorSpace /DeviceRGB",
          new Uint8Array([...red, ...blue, ...black, ...white])
        )
      )
      shows(page, [10, 10, red], [90, 10, blue], [10, 90, black], [90, 90, white])
    }))

  it.effect("are masked by another image, or paint the current colour through their own bits", () =>
    Effect.gen(function*() {
      const masked = yield* draw(
        `0 0 1 rg 0 0 100 100 re f ${place}`,
        image("/Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB /SMask 6 0 R", new Uint8Array(red), [
          pdfStreamText(
            "/Type /XObject /Subtype /Image /Width 2 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceGray",
            new Uint8Array([0, 255])
          )
        ])
      )
      shows(masked, [5, 50, blue], [95, 50, red])
      const stencil = image("/ImageMask true /Width 2 /Height 1 /BitsPerComponent 1", new Uint8Array([0b01000000]))
      yield* drawn(draw(`1 0 0 rg ${place}`, stencil), [5, 50, red], [95, 50, white])
    }))

  it.effect("are read from JPEG", () =>
    Effect.gen(function*() {
      const data = new Uint8ClampedArray(Arr.flatten(Arr.makeBy(256, (i) => [...(i % 16 < 8 ? red : blue), 255])))
      const jpeg = yield* Bitmap.encodeJpeg({ width: 16, height: 16, data }, { quality: 100 })
      const page = yield* draw(
        place,
        image("/Width 16 /Height 16 /BitsPerComponent 8 /ColorSpace /DeviceRGB /Filter /DCTDecode", jpeg)
      )
      shows(page, [20, 50, red], [80, 50, blue])
    }))

  it.effect("are left out and reported when they cannot be read, and the rest is drawn", () =>
    Effect.gen(function*() {
      for (const filter of ["JPXDecode", "JBIG2Decode", "DCTDecode"]) {
        const page = yield* draw(
          `q ${place} Q 1 0 0 rg 0 0 50 100 re f`,
          image(`/Width 1 /Height 1 /Filter /${filter}`, new Uint8Array(10))
        )
        assert.strictEqual(page.problems.length, 1)
        assert.include(page.problems[0]!, "cannot be decoded")
        shows(page, [25, 50, red])
      }
    }))

  describe("from scanners", () => {
    const bytes = (base64: string) => Effect.fromResult(Base64.decode(base64))

    const scan = [
      "....................",
      ".########...........",
      ".########...........",
      ".##.................",
      ".##.................",
      ".######.............",
      ".######..........#..",
      ".##.............##..",
      ".##............###..",
      ".##...........#####.",
      ".##.................",
      "....................",
      "####################",
      ".#.#.#.#.#.#.#.#.#.#",
      "#..................#",
      "#..................#",
      "#..................#",
      "#.......####.......#",
      ".........##.........",
      "...................."
    ]

    /** What a page of 100 × 100 shows in each of 20 × 20 cells. */
    const cells = (page: Bitmap.Bitmap) =>
      Arr.makeBy(
        20,
        (y) => Arr.makeBy(20, (x) => page.data[((y * 5 + 2) * page.width + x * 5 + 2) * 4]! < 128 ? "#" : ".").join("")
      )

    const drawScan = (dict: string, base64: string, more?: ReadonlyArray<ReadonlyArray<Part>>) =>
      Effect.flatMap(
        bytes(base64),
        (data) =>
          draw(place, image(`/Width 20 /Height 20 /BitsPerComponent 1 /ColorSpace /DeviceGray ${dict}`, data, more))
      )

    const group4 = "kcX56/JB4ILOH69PjGTUNDKHKHKHKHKHKHKHKHCVIRERER//PvFpjABABA=="

    it.effect("are read from faxes of each kind", () =>
      Effect.gen(function*() {
        const faxes = [
          [-1, group4],
          [
            0,
            "ABEAAjioABHFQACP1gAj9YAI5BgAjkdOACPh7gAj5E4AI+gxwAR+sAEQACahoABHQ6HQ6HQ6HQ6HQ6ABNUnQAJqk6ABNUnQAJqvfoAGnQAEQ"
          ],
          [
            4,
            "ABiAARHFgAxxUAAp6wAY/WACkgwAY5HTgApw8AGPkTgAtOADH6wAQwAZqGgAEyhyhyhyhyhyhyhyhwlABmqToAF4AM1SdAAs" +
            "+8AHToACGA=="
          ]
        ] as const
        for (const [k, data] of faxes) {
          const page = yield* drawScan(`/Filter /CCITTFaxDecode /DecodeParms << /K ${k} /Columns 20 >>`, data)
          assert.deepStrictEqual(cells(page), scan)
        }
      }))

    it.effect("leave a fax that is cut short white where it ends", () =>
      Effect.gen(function*() {
        const page = yield* drawScan(
          "/Filter /CCITTFaxDecode /DecodeParms << /K -1 /Columns 20 >>",
          group4.slice(0, 16)
        )
        assert.deepStrictEqual(cells(page).slice(0, 6), scan.slice(0, 6))
        assert.deepStrictEqual(cells(page).slice(-4), Arr.makeBy(4, () => ".".repeat(20)))
      }))

    it.effect("are read from JBIG2", () =>
      Effect.gen(function*() {
        const page = yield* drawScan(
          "/Filter /JBIG2Decode",
          "AAAAADAAAQAAABMAAAAUAAAAFAAAAAAAAAAAAAAAAAAAASYAAQAAADkAAAAUAAAAFAAAAAAAAAAAAAgD//3/Av7+/vFYvEkK" +
            "9JsURL5OJcRUUhXC4Mtkr9vAxN1f6hHL/6w="
        )
        assert.deepStrictEqual(page.problems, [])
        assert.deepStrictEqual(cells(page), scan)
      }))

    const text = "AAAAATAAAQAAABMAAAAUAAAAFAAAAAAAAAAAAAAAAAAAAgYgAAEAAAAeAAAAFAAAABQAAAAAAAAAAAAAEAAAAAOlqRshf/+s"

    it.effect("place the letters that a JBIG2 image shares with others", () =>
      Effect.gen(function*() {
        const letters = yield* bytes("AAAAAAAAAQAAABwAAAP//f8C/v7+AAAAAgAAAAJmTwgbZJzkS/+s")
        const page = yield* drawScan("/Filter /JBIG2Decode /DecodeParms << /JBIG2Globals 6 0 R >>", text, [
          pdfStreamText("", letters)
        ])
        assert.deepStrictEqual(page.problems, [])
        assert.deepStrictEqual(cells(page).slice(1, 14), [
          ".#####.##...........",
          ".#.....###..........",
          ".###....##..........",
          ".#..................",
          ".#..................",
          "....................",
          "....................",
          "....................",
          "...#####............",
          "...#................",
          "...###..............",
          "...#................",
          "...#................"
        ])
      }))

    it.effect("report the parts of a JBIG2 image that are missing", () =>
      Effect.gen(function*() {
        const page = yield* drawScan("/Filter /JBIG2Decode", text)
        assert.deepStrictEqual(page.problems, ["a JBIG2 image with damaged parts"])
      }))

    it.effect("are read from JPEG 2000, cut in tiles and with lost detail", () =>
      Effect.gen(function*() {
        const data = yield* bytes(
          "/0//UQAvAAAAAAAUAAAAFAAAAAAAAAAAAAAADAAAAAwAAAAAAAAAAAADBwEBBwEBBwEB/1IADAACAAEBAgQEAAD/XAARQl9S" +
            "UAVQBVBHV9NX01di/2QAJQABQ3JlYXRlZCBieSBPcGVuSlBFRyB2ZXJzaW9uIDIuNS40/5AACgAAAAAAigAB/5PD8AoI7Jfg" +
            "hgBLXwTzw/AKCOdcrh5wY3+3TM/YMAIvIaOlQQCeQ8BQ38PtBgAWlOrq0j/PzCQVkp24ghuj1A/PzCAWlFJF5d6Cg8D5xQAn" +
            "O8Gno1EkJTImw+0OACaPxBRSEV/m4pqheWuKw+0OACc7qDmLFQexw0++cRFw/5AACgABAAAAMgAB/5PH5g4I6Mk5IPNez9gc" +
            "AjQjQiLGS8H2gwAI685pz2uAgICAgID/kAAKAAIAAAB4AAH/k8PwBwiQkEc5M3/D8AkIfjHgioDmpn/P2CQBxJ+PBAuDsB/D" +
            "7QUAEkwTxb/PzBwRQnuKtDI/z8wYEk1vbIZ7wPnEgCc6o3rL/ynYf8PtCwAmjt+isO0qrIIXxMPtDAAnO559LsEvZ3nAUL//" +
            "kAAKAAMAAAAvAAH/k8fmDAiFdDqAIc/YGAHYS3GFP8H2goAIjE0yX4CAgICAgP/Z"
        )
        const page = yield* draw(place, image("/Width 20 /Height 20 /ColorSpace /DeviceRGB /Filter /JPXDecode", data))
        assert.deepStrictEqual(page.problems, [])
        shows(page, [2, 2, red], [47, 97, red], [52, 2, blue], [97, 97, blue])
      }))

    it.effect("show through where a JPEG 2000 image says so", () =>
      Effect.gen(function*() {
        const data = yield* bytes(
          "AAAADGpQICANCocKAAAAFGZ0eXBqcDIgAAAAAGpwMiAAAABPanAyaAAAABZpaGRyAAAAFAAAABQABAcHAAAAAAAPY29scgEA" +
            "AAAAABAAAAAiY2RlZgAEAAAAAAABAAEAAAACAAIAAAADAAMAAQAAAAABJmpwMmP/T/9RADIAAAAAABQAAAAUAAAAAAAAAAAA" +
            "AAAUAAAAFAAAAAAAAAAAAAQHAQEHAQEHAQEHAQH/UgAMAAAAAQACBAQAAf9cAApAQEhIUEhIUP9kACUAAUNyZWF0ZWQgYnkg" +
            "T3BlbkpQRUcgdmVyc2lvbiAyLjUuNP+QAAoAAAAAAKUAAf+T34DIIWgA6I9TfmEGOtgwV36ogwsYIG80Lvrku9+AIBFQU3Df" +
            "gNgRXtecLiwE26JZQAsiU9euAhRHsWknKyHIlX/PtDQTzf6OrdgKP6bh2jofx9oYABxNuiF8hicAyhg7P4DH2hIAHPm8INLc" +
            "Ru6/ofUFAAcX9vSwHawefn/PwBQnO8czF4DH2goAJo/CH++j7QQARkqc5//Z"
        )
        const dict = "/Width 20 /Height 20 /Filter /JPXDecode"
        const opaque = yield* draw(place, image(dict, data))
        shows(opaque, [20, 80, red], [80, 80, blue])
        const clear = yield* draw(place, image(`${dict} /SMaskInData 1`, data))
        shows(clear, [20, 20, red], [80, 20, blue], [20, 80, [255, 127, 127]], [80, 80, [127, 127, 255]])
      }))
  })
})

describe("annotations and forms", () => {
  const annotated = (annotation: string, more: ReadonlyArray<ReadonlyArray<Part>> = []) =>
    pageFile("0 1 1 rg 0 0 100 100 re f", {
      page: `/Annots [<< /Type /Annot /Rect [10 10 50 50] ${annotation} >>]`,
      more
    })

  it.effect("show their appearance, fitted to their place", () =>
    Effect.gen(function*() {
      const bytes = annotated("/Subtype /Stamp /AP << /N 5 0 R >>", [form("", "1 0 0 rg 0 0 100 100 re f")])
      yield* drawn(renderFile(bytes), [30, 70, red], [30, 40, [0, 255, 255]], [60, 70, [0, 255, 255]])
      yield* drawn(renderFile(bytes, { annotations: false }), [30, 70, [0, 255, 255]])
    }))

  it.effect("are left out when hidden", () =>
    Effect.gen(function*() {
      const bytes = annotated("/Subtype /Stamp /F 2 /AP << /N 5 0 R >>", [form("", "1 0 0 rg 0 0 100 100 re f")])
      yield* drawn(renderFile(bytes), [30, 70, [0, 255, 255]])
    }))

  it.effect("are drawn from what they describe when they have no appearance", () =>
    Effect.gen(function*() {
      const highlight = annotated("/Subtype /Highlight /C [1 1 0] /QuadPoints [10 50 50 50 10 10 50 10]")
      // Highlights darken what they cover, as a marker does
      yield* drawn(renderFile(highlight), [30, 70, [0, 255, 0]], [60, 70, [0, 255, 255]])
      const square = annotated("/Subtype /Square /C [1 0 0] /IC [0 0 1] /BS << /W 4 >>")
      yield* drawn(renderFile(square), [30, 70, blue], [11, 70, red])
    }))

  it.effect("show the values that fillForm sets", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(pdfFile(
        ["<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] /DA (/Helv 0 Tf 0 g) >> >>"],
        ["<< /Type /Pages /Kids [3 0 R] /Count 1 >>"],
        ["<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Annots [4 0 R] >>"],
        ["<< /Type /Annot /Subtype /Widget /FT /Tx /T (Name) /Rect [10 40 90 60] /P 3 0 R >>"]
      ))
      const empty = yield* Pdf.renderPage(doc, 1, { dpi: 72 })
      assert.isFalse(isInked(empty, 0, 0, 100, 100))
      const filled = yield* doc.pipe(Pdf.fillForm({ Name: "Ada" }), Pdf.renderPage(1, { dpi: 72 }))
      assert.isTrue(isInked(filled, 10, 40, 60, 60))
      assert.isFalse(isInked(filled, 0, 0, 100, 38))
    }))
})

describe("documents", () => {
  it.effect("are drawn before they are encoded, page by page", () =>
    Effect.gen(function*() {
      const doc = Pdf.empty.pipe(
        Pdf.append([
          Pdf.page([Pdf.drawing(50, 50, [{ op: "rect", x: 0, y: 0, width: 50, height: 50, fill: "FF0000" }])], {
            width: 100,
            height: 100,
            margin: 0
          }),
          Pdf.page([Pdf.paragraph("Second")], { width: 50, height: 60 })
        ])
      )
      const pages = yield* Pdf.render(doc, { dpi: 72 }).pipe(Stream.runCollect)
      assert.deepStrictEqual(Arr.map(pages, (page) => [page.page, page.width, page.height]), [
        [1, 100, 100],
        [2, 50, 60]
      ])
      shows(pages[0]!, [25, 25, red], [75, 75, white])
      const [second] = yield* Pdf.render(doc, { pages: [2] }).pipe(Stream.runCollect)
      assert.strictEqual(second?.page, 2)
    }))

  it.effect("show stamps that are not written yet", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(pageFile(""))
      const stamped = Pdf.stamp(doc, {
        ops: [{ op: "rect", x: 0, y: 0, width: 100, height: 100, fill: "0000FF" }]
      })
      yield* drawn(Pdf.renderPage(stamped, 1, { dpi: 72 }), [50, 50, blue])
    }))

  it.effect("leave out layers that are switched off", () =>
    Effect.gen(function*() {
      const page = yield* draw("/OC /Off BDC 0 0 100 100 re f EMC 1 0 0 rg 0 0 50 100 re f", {
        resources: "/Properties << /Off 5 0 R >>",
        catalog: "/OCProperties << /OCGs [5 0 R] /D << /OFF [5 0 R] >> >>",
        more: [["<< /Type /OCG /Name (Draft) >>"]]
      })
      shows(page, [25, 50, red], [75, 50, white])
    }))

  it.effect("keep the rest of a page with a damaged part", () =>
    Effect.gen(function*() {
      const page = yield* draw("/Bad Do 1 0 0 rg 0 0 100 100 re f", {
        resources: "/XObject << /Bad 5 0 R >>",
        more: [form("/Filter /FlateDecode", "not compressed")]
      })
      assert.strictEqual(page.problems.length, 1)
      assert.include(page.problems[0]!, "cannot be read")
      shows(page, [50, 50, red])
    }))

  it.effect("stop at the limits on what a page may draw", () =>
    Effect.gen(function*() {
      const error = yield* draw("0 0 1 1 re f ".repeat(20)).pipe(
        Effect.provideService(Pdf.ReadLimits, { maxStreamBytes: 1e6, maxPageItems: 10 }),
        Effect.flip
      )
      assert.include(error.message, "ReadLimits")
    }))
})
