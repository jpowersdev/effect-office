/**
 * Create, read, and edit OpenDocument Presentation (`.odp`) decks.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { dual } from "effect/Function"
import * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Str from "effect/String"
import type { Font, MissingFont } from "./Font.ts"
import { sourceBytes } from "./internal/fontSource.ts"
import { inspectImage } from "./internal/images.ts"
import {
  addOdfMedia,
  collectOdfText,
  decodeOdf,
  encodeOdf,
  ensureAutomaticStyle,
  getBody,
  makeOdfBudget,
  makeOdfPackage,
  mapBody,
  type OdfMetadata,
  type OdfPackage,
  readOdfMetadata,
  replaceOdfText,
  writeOdfMetadata
} from "./internal/odf.ts"
import { drawOdpSlide, type OdpSlideDrawing } from "./internal/odpSvg.ts"
import * as Fit from "./internal/pptxFit.ts"
import type { FindFont } from "./internal/render/glyphs.ts"
import type { RegisteredFace } from "./internal/slides/textFont.ts"
import { readFontOrThrow } from "./internal/ttf.ts"
import { child, childrenNamed, descendants, el, withChildren } from "./internal/xml.ts"
import { NotFound, OfficeError, Unsupported } from "./OfficeError.ts"

const mimeType = "application/vnd.oasis.opendocument.presentation"

/**
 * Presentation metadata stored in `meta.xml`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Metadata = OdfMetadata

/**
 * A positioned text box shape on an `.odp` slide (dimensions in cm).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TextBox {
  readonly _tag: "OdpTextBox"
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly fill?: string | undefined
  readonly paragraphs: ReadonlyArray<string>
}

/**
 * A positioned PNG or JPEG image on an `.odp` slide (dimensions in cm).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Image {
  readonly _tag: "OdpImage"
  readonly bytes: Uint8Array
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height?: number | undefined
  readonly alt?: string | undefined
}

/**
 * A positioned table on an `.odp` slide (dimensions in cm).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Table {
  readonly _tag: "OdpTable"
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly rows: ReadonlyArray<ReadonlyArray<string>>
}

/**
 * A shape placed on an `.odp` slide.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Shape = TextBox | Image | Table

/**
 * A new slide to append to an `.odp` presentation.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Slide {
  readonly _tag: "OdpSlide"
  readonly name?: string | undefined
  readonly title?: string | undefined
  readonly body?: ReadonlyArray<string> | undefined
  readonly shapes?: ReadonlyArray<Shape> | undefined
  readonly notes?: string | undefined
}

/**
 * A slide currently in an `.odp` presentation, keeping its XML intact.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface SlideNode {
  readonly _tag: "OdpSlideNode"
  readonly name: string
  readonly title: string | undefined
  readonly text: string
  readonly element: Xml.Element
}

/**
 * An immutable OpenDocument Presentation (`.odp`) deck.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Presentation extends Pipeable.Pipeable {
  readonly _tag: "OdpPresentation"
  readonly pkg: OdfPackage
  readonly fonts?: ReadonlyArray<RegisteredFace> | undefined
}

const make = (pkg: OdfPackage, fonts?: ReadonlyArray<RegisteredFace>): Presentation => ({
  _tag: "OdpPresentation",
  pkg,
  ...(fonts !== undefined && fonts.length > 0 ? { fonts } : {}),
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * An empty OpenDocument presentation.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Presentation = make(makeOdfPackage(mimeType, "office:presentation"))

/**
 * Creates a new slide.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const slide = (options: {
  readonly name?: string | undefined
  readonly title?: string | undefined
  readonly body?: ReadonlyArray<string> | undefined
  readonly shapes?: ReadonlyArray<Shape> | undefined
  readonly notes?: string | undefined
}): Slide => ({ _tag: "OdpSlide", ...options })

/**
 * Creates a positioned text box shape (coordinates and size in cm).
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const textBox = (
  box: Omit<TextBox, "_tag" | "paragraphs">,
  paragraphs: ReadonlyArray<string>
): TextBox => ({ _tag: "OdpTextBox", ...box, paragraphs })

/**
 * Creates a positioned PNG or JPEG image shape (coordinates and size in cm).
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const image = (
  bytes: Uint8Array,
  box: Omit<Image, "_tag" | "bytes">
): Image => ({ _tag: "OdpImage", bytes, ...box })

/**
 * Creates a positioned table shape (coordinates and size in cm).
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const table = (
  box: Omit<Table, "_tag" | "rows">,
  rows: ReadonlyArray<ReadonlyArray<string>>
): Table => ({ _tag: "OdpTable", ...box, rows })

const makeNotesElement = (text: string): Xml.Element =>
  el("presentation:notes", {}, [
    el(
      "draw:frame",
      {
        "presentation:class": "notes",
        "svg:x": "2cm",
        "svg:y": "14cm",
        "svg:width": "17cm",
        "svg:height": "12cm"
      },
      [el("draw:text-box", {}, Arr.map(Str.split("\n")(text), (line) => el("text:p", {}, [line])))]
    )
  ])

const renderSlideWithPkg = (
  pkg: OdfPackage,
  item: Slide | SlideNode,
  index: number
): readonly [OdfPackage, Xml.Element] => {
  if (item._tag === "OdpSlideNode") return [pkg, item.element] as const
  let nextPkg = pkg
  const frames: Array<Xml.Element> = []
  if (item.title !== undefined) {
    frames.push(
      el(
        "draw:frame",
        { "presentation:class": "title", "svg:x": "1.5cm", "svg:y": "1.5cm", "svg:width": "25cm", "svg:height": "3cm" },
        [el("draw:text-box", {}, [el("text:p", {}, [item.title])])]
      )
    )
  }
  if (item.body !== undefined && item.body.length > 0) {
    frames.push(
      el(
        "draw:frame",
        {
          "presentation:class": "outline",
          "svg:x": "1.5cm",
          "svg:y": "5.5cm",
          "svg:width": "25cm",
          "svg:height": "11cm"
        },
        [el("draw:text-box", {}, Arr.map(item.body, (line) => el("text:p", {}, [line])))]
      )
    )
  }
  for (const s of item.shapes ?? []) {
    if (s._tag === "OdpTextBox") {
      let styleAttr: { readonly [k: string]: string } = {}
      if (s.fill !== undefined) {
        const hex = Str.startsWith("#")(s.fill) ? s.fill : `#${s.fill}`
        const [updatedPkg, styleName] = ensureAutomaticStyle(
          nextPkg,
          `gr_${Str.replaceAll("#", "")(hex)}`,
          "graphic",
          [el("style:graphic-properties", { "draw:fill": "solid", "draw:fill-color": hex })]
        )
        nextPkg = updatedPkg
        styleAttr = { "draw:style-name": styleName }
      }
      frames.push(
        el(
          "draw:frame",
          {
            ...styleAttr,
            "svg:x": `${s.x.toFixed(2)}cm`,
            "svg:y": `${s.y.toFixed(2)}cm`,
            "svg:width": `${s.width.toFixed(2)}cm`,
            "svg:height": `${s.height.toFixed(2)}cm`
          },
          [el("draw:text-box", {}, Arr.map(s.paragraphs, (line) => el("text:p", {}, [line])))]
        )
      )
    } else if (s._tag === "OdpImage") {
      const info = inspectImage(s.bytes)
      const height = s.height ?? s.width * (info.height / info.width)
      const [updatedPkg, mediaPath] = addOdfMedia(nextPkg, s.bytes, info.extension, info.contentType)
      nextPkg = updatedPkg
      frames.push(
        el(
          "draw:frame",
          {
            "svg:x": `${s.x.toFixed(2)}cm`,
            "svg:y": `${s.y.toFixed(2)}cm`,
            "svg:width": `${s.width.toFixed(2)}cm`,
            "svg:height": `${height.toFixed(2)}cm`
          },
          [
            el("draw:image", {
              "xlink:href": mediaPath,
              "xlink:type": "simple",
              "xlink:show": "embed",
              "xlink:actuate": "onLoad"
            }),
            ...(s.alt === undefined ? [] : [el("svg:desc", {}, [s.alt])])
          ]
        )
      )
    } else {
      let cols = 1
      let authoredCells = 0
      for (const r of s.rows) {
        authoredCells += r.length
        if (r.length > cols) cols = r.length
      }
      if (s.rows.length > 0 && cols > Math.floor((authoredCells + 500_000) / s.rows.length)) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message:
              `ODP table (${s.rows.length} rows x ${cols} columns) exceeds the maximum implicit padding limit (500000 cells)`
          })
        })
      }
      frames.push(
        el(
          "draw:frame",
          {
            "svg:x": `${s.x.toFixed(2)}cm`,
            "svg:y": `${s.y.toFixed(2)}cm`,
            "svg:width": `${s.width.toFixed(2)}cm`,
            "svg:height": `${s.height.toFixed(2)}cm`
          },
          [
            el("table:table", {}, [
              el("table:table-column", { "table:number-columns-repeated": String(cols) }),
              ...Arr.map(s.rows, (row) =>
                el(
                  "table:table-row",
                  {},
                  Arr.makeBy(
                    cols,
                    (c) => el("table:table-cell", { "office:value-type": "string" }, [el("text:p", {}, [row[c] ?? ""])])
                  )
                ))
            ])
          ]
        )
      )
    }
  }
  if (item.notes !== undefined) {
    frames.push(makeNotesElement(item.notes))
  }
  return [nextPkg, el("draw:page", { "draw:name": item.name ?? `page${index + 1}` }, frames)] as const
}

/**
 * Reads the presentation's metadata (`meta.xml`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (self: Presentation): Metadata => readOdfMetadata(self.pkg)

/**
 * Updates the presentation's metadata (`meta.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setMetadata: {
  (meta: Metadata): (self: Presentation) => Presentation
  (self: Presentation, meta: Metadata): Presentation
} = dual(
  2,
  (self: Presentation, meta: Metadata): Presentation => make(writeOdfMetadata(self.pkg, meta), self.fonts)
)

/**
 * Lists the slides in an `.odp` presentation, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const nodes = (self: Presentation): ReadonlyArray<SlideNode> => {
  const body = getBody(self.pkg, "office:presentation")
  const budget = makeOdfBudget()
  return Arr.map(childrenNamed(body, "draw:page"), (page, idx): SlideNode => {
    const pageFrames = childrenNamed(page, "draw:frame")
    const titleFrame = Arr.filter(
      pageFrames,
      (f) => f.attributes["presentation:class"] === "title"
    )[0]
    const titleText = titleFrame === undefined
      ? undefined
      : Arr.join(
        Arr.filter(Arr.map(descendants(titleFrame, "text:p"), (p) => collectOdfText(p, budget)), Str.isNonEmpty),
        "\n"
      )
    const allText = Arr.join(
      Arr.filter(
        Arr.flatMap(pageFrames, (frame) => Arr.map(descendants(frame, "text:p"), (p) => collectOdfText(p, budget))),
        Str.isNonEmpty
      ),
      "\n"
    )
    return {
      _tag: "OdpSlideNode",
      name: page.attributes["draw:name"] ?? `page${idx + 1}`,
      title: titleText,
      text: allText,
      element: page
    }
  })
}

/**
 * Reads the speaker notes attached to a slide, or `undefined` if none exist.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const notes: {
  (slide: SlideNode): (self: Presentation) => string | undefined
  (self: Presentation, slide: SlideNode): string | undefined
} = dual(2, (_self: Presentation, slide: SlideNode): string | undefined => {
  const notesEl = child(slide.element, "presentation:notes")
  if (notesEl === undefined) return undefined
  const budget = makeOdfBudget()
  return Arr.join(Arr.map(descendants(notesEl, "text:p"), (p) => collectOdfText(p, budget)), "\n")
})

/**
 * Sets or replaces speaker notes on an existing slide.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setNotes: {
  (slide: SlideNode, text: string): (self: Presentation) => Presentation
  (self: Presentation, slide: SlideNode, text: string): Presentation
} = dual(3, (self: Presentation, slide: SlideNode, text: string): Presentation => {
  const notesEl = makeNotesElement(text)
  return make(
    mapBody(
      self.pkg,
      "office:presentation",
      (body) =>
        withChildren(
          body,
          Arr.map(body.children, (node) => {
            if (typeof node === "string" || node.name !== "draw:page") return node
            if (node !== slide.element && node.attributes["draw:name"] !== slide.name) return node
            const withoutNotes = Arr.filter(
              node.children,
              (c) => typeof c === "string" || c.name !== "presentation:notes"
            )
            return withChildren(node, [...withoutNotes, notesEl])
          })
        ),
      [notesEl]
    ),
    self.fonts
  )
})

/**
 * Appends slides to an `.odp` presentation.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (slides: ReadonlyArray<Slide | SlideNode>): (self: Presentation) => Presentation
  (self: Presentation, slides: ReadonlyArray<Slide | SlideNode>): Presentation
} = dual(2, (self: Presentation, slides: ReadonlyArray<Slide | SlideNode>): Presentation => {
  const start = nodes(self).length
  let pkg = self.pkg
  const rendered: Array<Xml.Element> = []
  for (let i = 0; i < slides.length; i++) {
    const [nextPkg, elNode] = renderSlideWithPkg(pkg, slides[i]!, start + i)
    pkg = nextPkg
    rendered.push(elNode)
  }
  return make(
    mapBody(
      pkg,
      "office:presentation",
      (body) => ({
        ...body,
        children: [...body.children, ...rendered]
      }),
      rendered
    ),
    self.fonts
  )
})

/**
 * Replaces each slide with the slides returned by `f`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (slide: SlideNode) => ReadonlyArray<Slide | SlideNode>): (self: Presentation) => Presentation
  (self: Presentation, f: (slide: SlideNode) => ReadonlyArray<Slide | SlideNode>): Presentation
} = dual(
  2,
  (self: Presentation, f: (slide: SlideNode) => ReadonlyArray<Slide | SlideNode>): Presentation => {
    const next = Arr.flatMap(nodes(self), f)
    let pkg = self.pkg
    const rendered: Array<Xml.Element> = []
    for (let i = 0; i < next.length; i++) {
      const [nextPkg, elNode] = renderSlideWithPkg(pkg, next[i]!, i)
      pkg = nextPkg
      rendered.push(elNode)
    }
    return make(
      mapBody(
        pkg,
        "office:presentation",
        (body) => ({
          ...body,
          children: rendered
        }),
        rendered
      ),
      self.fonts
    )
  }
)

/**
 * Replaces text across all slides.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const replaceText: {
  (search: string, replacement: string): (self: Presentation) => Presentation
  (self: Presentation, search: string, replacement: string): Presentation
} = dual(
  3,
  (self: Presentation, search: string, replacement: string): Presentation =>
    make(mapBody(self.pkg, "office:presentation", (body) => replaceOdfText(body, search, replacement)), self.fonts)
)

/**
 * Reads an OpenDocument Presentation (`.odp`) file.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Presentation, OfficeError> =>
  Effect.map(decodeOdf(bytes, mimeType, "office:presentation"), (pkg) => make(pkg))

/**
 * Writes an OpenDocument Presentation (`.odp`) file.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Presentation): Effect.Effect<Uint8Array, OfficeError> => encodeOdf(self.pkg)

/**
 * Registers a font file for `svg` so text in that typeface renders with its own glyphs.
 *
 * @stability experimental
 * @category rendering
 * @since 0.14.0
 */
export const registerFont: {
  (
    typeface: string,
    font: Uint8Array | Font,
    options?: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined }
  ): (self: Presentation) => Presentation
  (
    self: Presentation,
    typeface: string,
    font: Uint8Array | Font,
    options?: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined }
  ): Presentation
} = dual(
  (args) => Predicate.isTagged(args[0], "OdpPresentation"),
  (
    self: Presentation,
    typeface: string,
    font: Uint8Array | Font,
    options?: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined }
  ): Presentation => {
    if (Str.trim(typeface).length === 0) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: "A registered font needs the typeface slides name it by" })
      })
    }
    const bytes = sourceBytes(font)
    readFontOrThrow(bytes)
    const face: RegisteredFace = { typeface, bold: options?.bold ?? false, italic: options?.italic ?? false, bytes }
    const key = Fit.faceKey(face.typeface, face.bold, face.italic)
    const others = Arr.filter(self.fonts ?? [], (one) => Fit.faceKey(one.typeface, one.bold, one.italic) !== key)
    return make(self.pkg, [...others, face])
  }
)

/**
 * Options for `svg`: how to find fonts that are not registered, and fallback fonts for characters
 * a font does not cover.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export interface SvgOptions<E = never, R = never> {
  readonly findFont?: ((font: MissingFont) => Effect.Effect<Uint8Array | Font | undefined, E, R>) | undefined
  readonly fallbackFonts?: ReadonlyArray<Uint8Array | Font> | undefined
}

/**
 * An `.odp` slide drawn as SVG.
 *
 * **Details**
 *
 * `svg` is a whole SVG document, `width` and `height` pixels large as browsers count them, 96 to
 * the inch. `problems` says what could not be drawn as LibreOffice Impress shows it, such as a font
 * there is no file of or an unsupported shape or fill. It is empty for a slide drawn in full.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export interface SlideSvg {
  readonly svg: string
  readonly width: number
  readonly height: number
  readonly problems: ReadonlyArray<string>
}

/**
 * Draws an `.odp` slide as an SVG document, for previews, thumbnails and pages that show a deck.
 *
 * **When to use**
 *
 * Use to show OpenDocument slides without LibreOffice. Pictures are embedded and text is drawn as
 * glyph outlines so the SVG renders the same everywhere.
 *
 * **Details**
 *
 * Draws the master page background and shapes, slide background, frames (text boxes, images, and
 * tables), geometric shapes, lines, paths, and groups. Fails with an `OfficeError` (`NotFound`)
 * when `slide` is not in the presentation.
 *
 * **Example** (Drawing an ODP slide)
 *
 * ```ts import.meta.vitest
 * import { Effect } from "effect"
 * import { Odp } from "@jpowersdev/effect-office"
 *
 * const deck = Odp.empty.pipe(
 *   Odp.append([Odp.slide({ title: "Quarterly Update", body: ["On track"] })])
 * )
 * const drawn = await Effect.runPromise(Odp.svg(deck, Odp.nodes(deck)[0]!))
 * drawn.svg.startsWith("<svg ") // => true
 * drawn.problems // => []
 * ```
 *
 * @see registerFont to draw text in its own font
 * @stability experimental
 * @category rendering
 * @since 0.14.0
 */
export const svg: {
  <E = never, R = never>(
    slide: SlideNode,
    options?: SvgOptions<E, R>
  ): (self: Presentation) => Effect.Effect<SlideSvg, OfficeError | E, R>
  <E = never, R = never>(
    self: Presentation,
    slide: SlideNode,
    options?: SvgOptions<E, R>
  ): Effect.Effect<SlideSvg, OfficeError | E, R>
} = dual(
  (args) => Predicate.isTagged(args[0], "OdpPresentation"),
  Effect.fnUntraced(function*<E, R>(self: Presentation, slide: SlideNode, options?: SvgOptions<E, R>) {
    const body = getBody(self.pkg, "office:presentation")
    const pages = childrenNamed(body, "draw:page")
    const found = Arr.findFirst(pages, (p) => p === slide.element).pipe(
      (direct) =>
        direct._tag === "Some"
          ? direct
          : Arr.findFirst(
            pages,
            (p) => p.attributes["draw:name"] !== undefined && p.attributes["draw:name"] === slide.name
          )
    )
    if (found._tag === "None") {
      return yield* OfficeError.make({
        reason: NotFound.make({ message: `The presentation has no slide ${slide.name}` })
      })
    }
    const context = yield* Effect.context<R>()
    const look = options?.findFont
    const drawing: Effect.Effect<OdpSlideDrawing, OfficeError | E> = drawOdpSlide(self.pkg, found.value, {
      registered: self.fonts ?? [],
      findFont: look === undefined
        ? undefined
        : ((font: MissingFont) => Effect.provideContext(look(font), context)) as FindFont,
      fallbacks: options?.fallbackFonts ?? []
    })
    const drawn = yield* drawing
    return {
      svg: drawn.svg,
      width: Math.round(drawn.width * 4 / 3),
      height: Math.round(drawn.height * 4 / 3),
      problems: drawn.problems
    }
  })
)
