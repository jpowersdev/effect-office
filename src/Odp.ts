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
import * as Str from "effect/String"
import {
  collectOdfText,
  decodeOdf,
  encodeOdf,
  getBody,
  makeOdfPackage,
  mapBody,
  type OdfPackage,
  replaceOdfText
} from "./internal/odf.ts"
import { childrenNamed, descendants, el } from "./internal/xml.ts"
import type { OfficeError } from "./OfficeError.ts"

const mimeType = "application/vnd.oasis.opendocument.presentation"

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
}

const make = (pkg: OdfPackage): Presentation => ({
  _tag: "OdpPresentation",
  pkg,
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
export const empty: Presentation = /*#__PURE__*/ make(makeOdfPackage(mimeType, "office:presentation"))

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
}): Slide => ({ _tag: "OdpSlide", ...options })

const renderSlide = (item: Slide | SlideNode, index: number): Xml.Element => {
  if (item._tag === "OdpSlideNode") return item.element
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
  return el("draw:page", { "draw:name": item.name ?? `page${index + 1}` }, frames)
}

/**
 * Lists the slides in an `.odp` presentation, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const nodes = (self: Presentation): ReadonlyArray<SlideNode> => {
  const body = getBody(self.pkg, "office:presentation")
  return Arr.map(childrenNamed(body, "draw:page"), (page, idx): SlideNode => {
    const titleFrame = Arr.filter(
      childrenNamed(page, "draw:frame"),
      (f) => f.attributes["presentation:class"] === "title"
    )[0]
    const titleText = titleFrame === undefined
      ? undefined
      : Arr.join(Arr.filter(Arr.map(descendants(titleFrame, "text:p"), collectOdfText), Str.isNonEmpty), "\n")
    const allText = Arr.join(Arr.filter(Arr.map(descendants(page, "text:p"), collectOdfText), Str.isNonEmpty), "\n")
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
 * Appends slides to an `.odp` presentation.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (slides: ReadonlyArray<Slide | SlideNode>): (self: Presentation) => Presentation
  (self: Presentation, slides: ReadonlyArray<Slide | SlideNode>): Presentation
} = /*#__PURE__*/ dual(2, (self: Presentation, slides: ReadonlyArray<Slide | SlideNode>): Presentation => {
  const start = nodes(self).length
  return make(
    mapBody(self.pkg, "office:presentation", (body) => ({
      ...body,
      children: [...body.children, ...Arr.map(slides, (s, i) => renderSlide(s, start + i))]
    }))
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
} = /*#__PURE__*/ dual(
  2,
  (self: Presentation, f: (slide: SlideNode) => ReadonlyArray<Slide | SlideNode>): Presentation => {
    const next = Arr.flatMap(nodes(self), f)
    return make(
      mapBody(self.pkg, "office:presentation", (body) => ({
        ...body,
        children: Arr.map(next, (s, i) => renderSlide(s, i))
      }))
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
} = /*#__PURE__*/ dual(
  3,
  (self: Presentation, search: string, replacement: string): Presentation =>
    make(mapBody(self.pkg, "office:presentation", (body) => replaceOdfText(body, search, replacement)))
)

/**
 * Reads an OpenDocument Presentation (`.odp`) file.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Presentation, OfficeError> =>
  Effect.map(decodeOdf(bytes, mimeType, "office:presentation"), make)

/**
 * Writes an OpenDocument Presentation (`.odp`) file.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Presentation): Effect.Effect<Uint8Array, OfficeError> => encodeOdf(self.pkg)
