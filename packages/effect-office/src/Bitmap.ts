/**
 * Pictures made of pixels, and the PNG and JPEG files they can be saved as.
 *
 * `Pdf.render` draws the pages of a PDF as bitmaps.
 *
 * @stability experimental
 * @since 0.9.0
 */
import * as Effect from "effect/Effect"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Predicate from "effect/Predicate"
import { hexChannels } from "./internal/render/hex.ts"
import { writeJpeg } from "./internal/render/jpegWriter.ts"
import { writePng } from "./internal/render/png.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

/**
 * A picture as rows of pixels, from the top left.
 *
 * **Details**
 *
 * `data` holds four bytes a pixel: red, green, blue and alpha, where 255 is opaque. Colours
 * are not multiplied by their alpha. The same layout is used by `ImageData` in browsers and
 * by most image libraries.
 *
 * @stability experimental
 * @category models
 * @since 0.9.0
 */
export interface Bitmap {
  readonly width: number
  readonly height: number
  readonly data: Uint8ClampedArray
}

const invalid = (message: string) => Effect.fail(OfficeError.make({ reason: Unsupported.make({ message }) }))

const isSize = (value: number): boolean => Number.isInteger(value) && value > 0

const checked = (self: Bitmap, largest: number, format: string): Effect.Effect<void, OfficeError> =>
  !isSize(self.width) || !isSize(self.height) || self.data.length !== self.width * self.height * 4
    ? invalid(`A bitmap of ${self.width} × ${self.height} pixels cannot have ${self.data.length} bytes`)
    : self.width > largest || self.height > largest
    ? invalid(`A ${format} is at most ${largest} pixels wide and high; the bitmap is ${self.width} × ${self.height}`)
    : Effect.void

/**
 * Writes a bitmap as a PNG file, which keeps every pixel as it is.
 *
 * **When to use**
 *
 * Use to save pages of text and drawings, pictures to edit further, and anything with
 * transparency. `encodeJpeg` makes smaller files of photographs and scans.
 *
 * **Details**
 *
 * Bitmaps without colour or without transparency are stored without them, which makes the
 * file smaller. Fails with an `OfficeError` when `data` does not have four bytes a pixel.
 *
 * **Example** (Saving two pixels)
 *
 * ```ts import.meta.vitest
 * import { Effect } from "effect"
 * import { Bitmap } from "@jpowersdev/effect-office"
 *
 * const bitmap: Bitmap.Bitmap = {
 *   width: 2,
 *   height: 1,
 *   data: new Uint8ClampedArray([255, 0, 0, 255, 0, 0, 255, 128])
 * }
 * const png = await Effect.runPromise(Bitmap.encodePng(bitmap))
 * new TextDecoder("latin1").decode(png.subarray(1, 4)) // => "PNG"
 * ```
 *
 * @see encodeJpeg for smaller files of photographs and scans
 * @stability experimental
 * @category encoding
 * @since 0.9.0
 */
export const encodePng = (self: Bitmap): Effect.Effect<Uint8Array, OfficeError> =>
  checked(self, 0x7fffffff, "PNG").pipe(Effect.andThen(writePng(self.width, self.height, self.data)))

/**
 * Writes a bitmap as a JPEG file, which is smaller than a PNG for photographs and scans.
 *
 * **Details**
 *
 * `quality` goes from 1 to 100 and is 85 when left out. From 90 up, colours keep their full
 * detail; below that they are kept at half of it, as cameras do. JPEG has no transparency,
 * so what is see-through is put over `background`, a hex colour that is white when left out.
 * Fails with an `OfficeError` when `data` does not have four bytes a pixel, or when the
 * bitmap is more than 65,535 pixels wide or high.
 *
 * **Gotchas**
 *
 * JPEG leaves faint marks around sharp edges, so text looks cleaner in a PNG.
 *
 * **Example** (Saving a page as a JPEG)
 *
 * ```ts import.meta.vitest
 * import { Effect } from "effect"
 * import { Bitmap, Pdf } from "@jpowersdev/effect-office"
 *
 * const doc = Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.paragraph("Unit 4 West")])]))
 * const jpeg = await Pdf.renderPage(doc, 1, { width: 200 }).pipe(
 *   Effect.flatMap(Bitmap.encodeJpeg({ quality: 70 })),
 *   Effect.runPromise
 * )
 * Array.from(jpeg.subarray(0, 2)) // => [255, 216]
 * ```
 *
 * @see encodePng to keep every pixel as it is
 * @stability experimental
 * @category encoding
 * @since 0.9.0
 */
export const encodeJpeg: {
  (options?: { readonly quality?: number | undefined; readonly background?: string | undefined }): (
    self: Bitmap
  ) => Effect.Effect<Uint8Array, OfficeError>
  (
    self: Bitmap,
    options?: { readonly quality?: number | undefined; readonly background?: string | undefined }
  ): Effect.Effect<Uint8Array, OfficeError>
} = dual(
  (args) => Predicate.hasProperty(args[0], "data"),
  (
    self: Bitmap,
    options?: { readonly quality?: number | undefined; readonly background?: string | undefined }
  ): Effect.Effect<Uint8Array, OfficeError> =>
    checked(self, 65_535, "JPEG").pipe(
      Effect.andThen(Effect.sync(() =>
        writeJpeg(
          self.width,
          self.height,
          self.data,
          Num.clamp(options?.quality ?? 85, { minimum: 1, maximum: 100 }),
          hexChannels(options?.background ?? "FFFFFF")
        )
      ))
    )
)
