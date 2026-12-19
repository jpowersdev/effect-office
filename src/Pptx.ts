/**
 * Create and edit PowerPoint presentations.
 *
 * A `Presentation` is an immutable value and every edit returns a new one. New
 * slides fill the placeholders of a layout. Slides that are already in a
 * presentation come back as a `Node`, which can be kept, moved, copied or removed.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { dual, pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import type * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { type CoreMetadata, corePropsPath, readCoreMetadata, writeCoreMetadata } from "./internal/coreProps.ts"
import { makeFile, openFile } from "./internal/file.ts"
import { inspectImage } from "./internal/images.ts"
import * as Replace from "./internal/replace.ts"
import * as Theme from "./internal/theme.ts"
import {
  child,
  childrenNamed,
  descend,
  descendants,
  el,
  elements,
  mapChildren,
  ownText,
  updateChild,
  withChildren
} from "./internal/xml.ts"
import { NotFound, OfficeError, Unsupported } from "./OfficeError.ts"
import * as Opc from "./Opc.ts"
import * as RichText from "./RichText.ts"

// -- models -----------------------------------------------------------------

/**
 * A PowerPoint presentation.
 *
 * **Details**
 *
 * `main` is the path of the part that lists the slides, usually
 * `ppt/presentation.xml`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Presentation extends Pipeable.Pipeable {
  readonly _tag: "Presentation"
  readonly package: Opc.Package
  readonly main: string
}

/**
 * Outline of a shape on a slide.
 *
 * **Details**
 *
 * `color` is hex RGB, and `width` is in points (default `1`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ShapeBorder {
  readonly color: string
  readonly width?: number | undefined
}

/**
 * Preset DrawingML shape geometry for slide shapes.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type ShapeGeometry =
  | "rect"
  | "roundRect"
  | "ellipse"
  | "triangle"
  | "diamond"
  | "rightArrow"
  | "leftArrow"
  | "line"
  | "wedgeRoundRectCallout"

/**
 * Slide transition effect.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface SlideTransition {
  readonly kind: "fade" | "push" | "wipe" | "split" | "cut"
  readonly speed?: "slow" | "med" | "fast" | undefined
}

/**
 * Presentation core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Metadata = CoreMetadata

/**
 * Text or vector shape at a fixed place on a slide, measured in inches from the top left.
 *
 * **Details**
 *
 * `fill` is a hex RGB background color, `padding` is in inches, `lineSpacing` is
 * a multiple of single spacing, `spaceAfter` is in points, `rotation` is in
 * degrees, `opacity` is `0..1`, and `link` attaches a click hyperlink URL.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TextBox {
  readonly _tag: "TextBox"
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly geometry?: ShapeGeometry | undefined
  readonly fill?: string | undefined
  readonly opacity?: number | undefined
  readonly rotation?: number | undefined
  readonly border?: ShapeBorder | undefined
  readonly rounded?: boolean | undefined
  readonly link?: string | undefined
  readonly align?: "left" | "center" | "right" | undefined
  readonly valign?: "top" | "middle" | "bottom" | undefined
  readonly padding?: number | undefined
  readonly lineSpacing?: number | undefined
  readonly spaceAfter?: number | undefined
  readonly paragraphs: ReadonlyArray<RichText.Content>
}

/**
 * A PNG or JPEG image at a fixed place on a slide, measured in inches from the top left.
 *
 * **Details**
 *
 * When `height` is omitted, it follows the image's aspect ratio.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Image {
  readonly _tag: "Image"
  readonly bytes: Uint8Array
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height?: number | undefined
  readonly alt?: string | undefined
}

/**
 * A styled or spanning table cell (`colSpan` / `rowSpan`) for `Pptx.table`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TableCell {
  readonly _tag: "TableCell"
  readonly content: RichText.Content
  readonly colSpan?: number | undefined
  readonly rowSpan?: number | undefined
  readonly fill?: string | undefined
  readonly color?: string | undefined
  readonly bold?: boolean | undefined
  readonly align?: "left" | "center" | "right" | undefined
}

/**
 * A table placed on a slide, measured in inches from the top left.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Table {
  readonly _tag: "Table"
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly rows: ReadonlyArray<ReadonlyArray<RichText.Content | TableCell>>
  readonly header?: boolean | undefined
  readonly headerFill?: string | undefined
  readonly headerColor?: string | undefined
  readonly stripeFill?: string | undefined
  readonly borderColor?: string | undefined
  readonly columnWidths?: ReadonlyArray<number> | undefined
}

/**
 * A shape placed on a slide: a text box, an image, or a table.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Shape = TextBox | Image | Table

/**
 * A new slide.
 *
 * **Details**
 *
 * `title` and `body` fill the placeholders of the layout, which decides where they
 * go and how they look. Each item of `body` is a paragraph. `background` is a hex
 * RGB color that covers the slide.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Slide {
  readonly _tag: "Slide"
  readonly layout: string
  readonly background?: string | undefined
  readonly title?: RichText.Content | undefined
  readonly body?: ReadonlyArray<RichText.Content> | undefined
  readonly shapes?: ReadonlyArray<Shape> | undefined
  readonly notes?: string | undefined
  readonly transition?: SlideTransition | undefined
}

/**
 * A slide that is already in a presentation.
 *
 * **Details**
 *
 * `text` is all the text on the slide, with one line for each paragraph.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Node {
  readonly _tag: "Node"
  readonly path: string
  readonly layout: string | undefined
  readonly title: string | undefined
  readonly text: string
}

/**
 * Creates formatted text.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const text = RichText.text

/**
 * Creates a slide from the layout with a name, such as `"Title and Content"`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const slide = (layout: string, options: {
  readonly background?: string | undefined
  readonly title?: RichText.Content | undefined
  readonly body?: ReadonlyArray<RichText.Content> | undefined
  readonly shapes?: ReadonlyArray<Shape> | undefined
  readonly notes?: string | undefined
  readonly transition?: SlideTransition | undefined
}): Slide => ({ _tag: "Slide", layout, ...options })

/**
 * Creates a styled or spanning table cell for `Pptx.table`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const cell = (
  content: RichText.Content,
  options?: Omit<TableCell, "_tag" | "content">
): TableCell => ({ _tag: "TableCell", content, ...options })

/**
 * Creates a text box or preset geometry shape. Positions, sizes and padding are in inches.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const textBox = (
  box: Omit<TextBox, "_tag" | "paragraphs">,
  paragraphs: ReadonlyArray<RichText.Content>
): TextBox => ({ _tag: "TextBox", ...box, paragraphs })

/**
 * Creates a PNG or JPEG image shape. Positions and sizes are in inches.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const image = (
  bytes: Uint8Array,
  box: {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height?: number | undefined
    readonly alt?: string | undefined
  }
): Image => ({ _tag: "Image", bytes, ...box })

/**
 * Creates a table shape. Positions and sizes are in inches.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (
  box: Omit<Table, "_tag" | "rows">,
  rows: ReadonlyArray<ReadonlyArray<RichText.Content | TableCell>>
): Table => ({ _tag: "Table", ...box, rows })

// -- empty presentation -----------------------------------------------------

const slideType = (name: string) => `application/vnd.openxmlformats-officedocument.presentationml.${name}+xml`

const make = (pkg: Opc.Package, main: string): Presentation => makeFile("Presentation", pkg, main)

const idOf = (pkg: Opc.Package, owner: string, path: string): string =>
  Arr.filter(Opc.relationships(pkg, owner), (rel) => rel.path === path)[0]?.id ?? ""

const main = "ppt/presentation.xml"
const masterPath = "ppt/slideMasters/slideMaster1.xml"

/**
 * A widescreen presentation without slides.
 *
 * **Details**
 *
 * Its layouts are `"Title Slide"`, `"Title and Content"`, `"Title Only"` and
 * `"Blank"`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Presentation = pipe(
  Opc.addPart(Opc.empty, "", {
    path: main,
    type: "officeDocument",
    contentType: slideType("presentation.main"),
    xml: el("p:presentation", Theme.xmlns)
  }),
  (pkg) =>
    Opc.addPart(pkg, main, {
      path: masterPath,
      type: "slideMaster",
      contentType: slideType("slideMaster"),
      xml: Theme.master([])
    }),
  (pkg) =>
    Arr.reduce(Theme.layouts, pkg, (pkg, xml, index) => {
      const path = `ppt/slideLayouts/slideLayout${index + 1}.xml`
      return Opc.relate(
        Opc.addPart(pkg, masterPath, { path, type: "slideLayout", contentType: slideType("slideLayout"), xml }),
        path,
        "slideMaster",
        masterPath
      )
    }),
  (pkg) =>
    Opc.addPart(pkg, masterPath, {
      path: "ppt/theme/theme1.xml",
      type: "theme",
      contentType: "application/vnd.openxmlformats-officedocument.theme+xml",
      xml: Theme.theme
    }),
  (pkg) => {
    const layouts = Arr.map(Opc.related(pkg, masterPath, "slideLayout"), (path) => idOf(pkg, masterPath, path))
    return Opc.setXml(pkg, masterPath, Theme.master(layouts))
  },
  (pkg) =>
    Opc.setXml(
      pkg,
      main,
      el("p:presentation", Theme.xmlns, [
        el("p:sldMasterIdLst", {}, [
          el("p:sldMasterId", { id: "2147483648", "r:id": idOf(pkg, main, masterPath) })
        ]),
        el("p:sldIdLst"),
        el("p:sldSz", { cx: Theme.emu(40 / 3), cy: Theme.emu(7.5) }),
        el("p:notesSz", { cx: Theme.emu(7.5), cy: Theme.emu(10) })
      ])
    ),
  (pkg) => make(pkg, main)
)

// -- reading ----------------------------------------------------------------

const root = (presentation: Presentation): Xml.Element => Opc.getXml(presentation.package, presentation.main)!

interface SlideId {
  readonly path: string
  readonly element: Xml.Element
}

const slideIds = (presentation: Presentation): ReadonlyArray<SlideId> => {
  const paths = new Map(
    Arr.map(Opc.relationships(presentation.package, presentation.main), (rel) => [rel.id, rel.path])
  )
  return Arr.flatMap(elements(child(root(presentation), "p:sldIdLst") ?? el("p:sldIdLst")), (element) => {
    const path = paths.get(relationshipId(element))
    return path === undefined ? [] : [{ path, element }]
  })
}

// The prefix of `r:id` is the producer's choice, and slides also have a plain `id`
const relationshipId = (element: Xml.Element): string =>
  Arr.filter(Record.toEntries(element.attributes), ([name]) => Str.endsWith(":id")(name))[0]?.[1] ?? ""

interface Layout {
  readonly name: string
  readonly path: string
  readonly xml: Xml.Element
}

const layoutsOf = (presentation: Presentation): ReadonlyArray<Layout> =>
  pipe(
    Opc.related(presentation.package, presentation.main, "slideMaster"),
    Arr.flatMap((master) => Opc.related(presentation.package, master, "slideLayout")),
    Arr.flatMap((path) => {
      const xml = Opc.getXml(presentation.package, path)
      return xml === undefined ? [] : [{ name: child(xml, "p:cSld")?.attributes.name ?? "", path, xml }]
    })
  )

/**
 * Metadata about a slide layout and its placeholders.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface LayoutInfo {
  readonly name: string
  readonly placeholders: ReadonlyArray<string>
}

/**
 * Lists the names of the layouts that slides can use.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const layouts = (presentation: Presentation): ReadonlyArray<string> =>
  presentation.pipe(layoutsOf, Arr.map((layout) => layout.name))

/**
 * Lists each slide layout along with its placeholder types.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const layoutInfo = (presentation: Presentation): ReadonlyArray<LayoutInfo> =>
  presentation.pipe(
    layoutsOf,
    Arr.map((layout): LayoutInfo => ({
      name: layout.name,
      placeholders: Arr.flatMap(shapesOf(layout.xml), (s) => {
        const ph = placeholderOf(s)
        return ph === undefined ? [] : [ph.attributes.type ?? "obj"]
      })
    }))
  )

/**
 * Reads the presentation's core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (presentation: Presentation): Metadata => readCoreMetadata(presentation.package)

/**
 * Updates the presentation's core metadata (`docProps/core.xml`).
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
  (self: Presentation, meta: Metadata): Presentation => make(writeCoreMetadata(self.package, meta), self.main)
)

const notesBodyShape = (id: string, text: string): Xml.Element =>
  el("p:sp", {}, [
    el("p:nvSpPr", {}, [
      el("p:cNvPr", { id, name: "Notes Placeholder 1" }),
      el("p:cNvSpPr", {}, [el("a:spLocks", { noGrp: "1" })]),
      el("p:nvPr", {}, [el("p:ph", { type: "body", idx: "1" })])
    ]),
    el("p:spPr"),
    el("p:txBody", {}, [
      el("a:bodyPr"),
      el("a:lstStyle"),
      ...Arr.map(Str.split("\n")(text), (line) => paragraphElement(line))
    ])
  ])

const nextShapeId = (xml: Xml.Element): number => {
  let maxId = 1
  for (const cNvPr of descendants(xml, "p:cNvPr")) {
    const n = Number(cNvPr.attributes.id)
    if (Number.isInteger(n) && n > maxId) maxId = n
  }
  return maxId + 1
}

const notesSlideXml = (text: string): Xml.Element =>
  el("p:notes", Theme.xmlns, [
    el("p:cSld", {}, [
      el("p:spTree", {}, [
        el("p:nvGrpSpPr", {}, [
          el("p:cNvPr", { id: "1", name: "" }),
          el("p:cNvGrpSpPr"),
          el("p:nvPr")
        ]),
        el("p:grpSpPr", {}, [
          el("a:xfrm", {}, [
            el("a:off", { x: "0", y: "0" }),
            el("a:ext", { cx: "0", cy: "0" }),
            el("a:chOff", { x: "0", y: "0" }),
            el("a:chExt", { cx: "0", cy: "0" })
          ])
        ]),
        notesBodyShape("2", text)
      ])
    ]),
    el("p:clrMapOvr", {}, [el("a:masterClrMapping")])
  ])

const isNotesBody = (shape: Xml.Element): boolean => placeholderOf(shape)?.attributes.type === "body"

const updateNotesBodyXml = (existingXml: Xml.Element, text: string): Xml.Element => {
  const newParagraphs = Arr.map(Str.split("\n")(text), (line) => paragraphElement(line))
  let updated = false
  const mapped = mapChildren(existingXml, (node) => {
    if (node.name !== "p:cSld") return node
    return mapChildren(node, (cSldChild) => {
      if (cSldChild.name !== "p:spTree") return cSldChild
      return mapChildren(cSldChild, (sp) => {
        if (updated || sp.name !== "p:sp" || !isNotesBody(sp)) return sp
        updated = true
        return updateChild(sp, "p:txBody", [], (txBody) => {
          const bodyPr = child(txBody, "a:bodyPr") ?? el("a:bodyPr")
          const lstStyle = child(txBody, "a:lstStyle") ?? el("a:lstStyle")
          return el("p:txBody", {}, [bodyPr, lstStyle, ...newParagraphs])
        })
      })
    })
  })
  if (updated) return mapped
  // Preserve existing shapes (footers, headers, slide thumbnails) and insert before trailing p:extLst
  let appended = false
  const bodyShape = notesBodyShape(String(nextShapeId(existingXml)), text)
  const withAppended = mapChildren(existingXml, (node) => {
    if (node.name !== "p:cSld") return node
    return mapChildren(node, (cSldChild) => {
      if (cSldChild.name !== "p:spTree") return cSldChild
      appended = true
      const extIdx = Arr.findFirstIndex(cSldChild.children, (ch) => typeof ch !== "string" && ch.name === "p:extLst")
      const nextChildren = Option.isNone(extIdx)
        ? [...cSldChild.children, bodyShape]
        : [
          ...cSldChild.children.slice(0, extIdx.value),
          bodyShape,
          ...cSldChild.children.slice(extIdx.value)
        ]
      return withChildren(cSldChild, nextChildren)
    })
  })
  return appended ? withAppended : notesSlideXml(text)
}

const attachNotesPart = (pkg: Opc.Package, slidePath: string, text: string): Opc.Package => {
  const existing = Opc.related(pkg, slidePath, "notesSlide")[0]
  if (existing !== undefined) {
    const existingXml = Opc.getXml(pkg, existing)
    return Opc.setXml(
      pkg,
      existing,
      existingXml === undefined ? notesSlideXml(text) : updateNotesBodyXml(existingXml, text)
    )
  }
  const xml = notesSlideXml(text)
  const notesPath = Opc.freePath(pkg, "ppt/notesSlides/notesSlide")
  const withNotes = Opc.addPart(pkg, slidePath, {
    path: notesPath,
    type: "notesSlide",
    contentType: slideType("notesSlide"),
    xml
  })
  return Opc.relate(withNotes, notesPath, "slide", slidePath)
}

/**
 * Reads the speaker notes text attached to a slide, or `undefined` if none exist.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const notes: {
  (slide: Node): (self: Presentation) => string | undefined
  (self: Presentation, slide: Node): string | undefined
} = dual(2, (self: Presentation, slide: Node): string | undefined => {
  const notesPath = Opc.related(self.package, slide.path, "notesSlide")[0]
  if (notesPath === undefined) return undefined
  const xml = Opc.getXml(self.package, notesPath)
  if (xml === undefined) return undefined
  const body = Arr.filter(shapesOf(xml), isNotesBody)[0]
  return body === undefined ? undefined : textOf(body)
})

/**
 * Sets or replaces the speaker notes on an existing slide.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setNotes: {
  (slide: Node, text: string): (self: Presentation) => Presentation
  (self: Presentation, slide: Node, text: string): Presentation
} = dual(
  3,
  (self: Presentation, slide: Node, text: string): Presentation =>
    make(attachNotesPart(self.package, slide.path, text), self.main)
)

const shapesOf = (xml: Xml.Element): ReadonlyArray<Xml.Element> =>
  childrenNamed(descend(xml, "p:cSld", "p:spTree") ?? el("p:spTree"), "p:sp")

const placeholderOf = (shape: Xml.Element): Xml.Element | undefined => descend(shape, "p:nvSpPr", "p:nvPr", "p:ph")

const isTitle = (shape: Xml.Element): boolean =>
  Arr.contains(["title", "ctrTitle"], placeholderOf(shape)?.attributes.type ?? "")

// A placeholder without a type holds any content
const isBody = (shape: Xml.Element): boolean =>
  placeholderOf(shape) !== undefined &&
  Arr.contains(["body", "subTitle", "obj"], placeholderOf(shape)?.attributes.type ?? "obj")

const textOf = (element: Xml.Element): string =>
  pipe(
    descendants(element, "a:p"),
    Arr.map((paragraph) =>
      pipe(
        elements(paragraph),
        Arr.map((node) => node.name === "a:br" ? "\n" : ownText(child(node, "a:t"))),
        Arr.join("")
      )
    ),
    Arr.join("\n")
  )

/**
 * Lists the slides of a presentation, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const nodes = (presentation: Presentation): ReadonlyArray<Node> => {
  const names = new Map(presentation.pipe(layoutsOf, Arr.map((layout) => [layout.path, layout.name] as const)))
  return presentation.pipe(
    slideIds,
    Arr.map(({ path }): Node => {
      const xml = Opc.getXml(presentation.package, path)!
      const title = Arr.filter(shapesOf(xml), isTitle)[0]
      const layout = Opc.related(presentation.package, path, "slideLayout")[0]
      return {
        _tag: "Node",
        path,
        layout: layout === undefined ? undefined : names.get(layout),
        title: title === undefined ? undefined : textOf(title),
        text: textOf(xml)
      }
    })
  )
}

// -- editing ----------------------------------------------------------------

/**
 * Adds slides at the end of a presentation.
 *
 * **Gotchas**
 *
 * Throws when the presentation has no such layout, or the layout has no
 * placeholder for the title or body.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (slides: ReadonlyArray<Slide | Node>): (self: Presentation) => Presentation
  (self: Presentation, slides: ReadonlyArray<Slide | Node>): Presentation
} = dual(
  2,
  (self: Presentation, slides: ReadonlyArray<Slide | Node>): Presentation =>
    self.pipe(nodes, Arr.appendAll(slides), (all) => setSlides(self, all))
)

/**
 * Replaces each slide with the slides that `f` returns for it.
 *
 * **Details**
 *
 * `[node]` keeps a slide, `[]` removes it along with its notes, and
 * `[node, slide(…)]` inserts after it. A node that is returned again is copied,
 * without its notes and comments.
 *
 * **Gotchas**
 *
 * - Return nodes of the same presentation only.
 * - Throws in the same cases as `append`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (node: Node) => ReadonlyArray<Slide | Node>): (self: Presentation) => Presentation
  (self: Presentation, f: (node: Node) => ReadonlyArray<Slide | Node>): Presentation
} = dual(
  2,
  (self: Presentation, f: (node: Node) => ReadonlyArray<Slide | Node>): Presentation =>
    self.pipe(nodes, Arr.flatMap((node) => f(node)), (slides) => setSlides(self, slides))
)

/**
 * Replaces text on every slide and in the speaker notes.
 *
 * **Details**
 *
 * A match can span runs of different formatting, and the replacement takes the
 * formatting of the run that the match starts in. Matches do not cross paragraphs
 * or line breaks.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const replaceText: {
  (search: string, replacement: string): (self: Presentation) => Presentation
  (self: Presentation, search: string, replacement: string): Presentation
} = dual(3, (self: Presentation, search: string, replacement: string): Presentation =>
  make(
    self.pipe(
      textParts,
      Arr.reduce(self.package, (pkg, path) => {
        const xml = Opc.getXml(pkg, path)
        return xml === undefined ? pkg : Opc.setXml(pkg, path, Replace.replaceText(xml, markup, search, replacement))
      })
    ),
    self.main
  ))

const textParts = (presentation: Presentation): ReadonlyArray<string> => {
  const slides = Opc.related(presentation.package, presentation.main, "slide")
  return [...slides, ...Arr.flatMap(slides, (path) => Opc.related(presentation.package, path, "notesSlide"))]
}

const markup: Replace.Markup = {
  paragraph: "a:p",
  text: "a:t",
  breaks: ["a:br"],
  skip: ["a:pPr", "a:endParaRPr"],
  make: (text) => el("a:t", {}, [text])
}

/** Makes the presentation consist of `slides`, reusing the parts of those it already has. */
const setSlides = (self: Presentation, slides: ReadonlyArray<Slide | Node>): Presentation => {
  const existing = slideIds(self)
  const byPath = new Map(Arr.map(existing, (slide) => [slide.path, slide.element]))
  const used = new Set<string>()
  // Ids below 256 are reserved
  let nextId = Arr.reduce(existing, 255, (max, slide) => Math.max(max, Number(slide.element.attributes.id))) + 1
  let pkg = self.package
  const ids = Arr.map(slides, (slide) => {
    const kept = slide._tag === "Node" && !used.has(slide.path) ? byPath.get(slide.path) : undefined
    if (slide._tag === "Node" && kept !== undefined) {
      used.add(slide.path)
      return kept
    }
    const path = Opc.freePath(pkg, "ppt/slides/slide")
    pkg = slide._tag === "Node"
      ? copySlide(pkg, self.main, slide.path, path)
      : addSlide(pkg, self, slide, path)
    return el("p:sldId", {
      id: String(nextId++),
      "r:id": idOf(pkg, self.main, path),
      "xmlns:r": Theme.relationships
    })
  })
  const removed = Arr.filter(existing, (slide) => !used.has(slide.path))
  const removedIds = new Set(Arr.map(removed, (slide) => slide.element.attributes.id))
  const main = updateChild(
    removeFromSections(root(self), removedIds),
    "p:sldIdLst",
    ["p:sldSz", "p:notesSz"],
    (list) => withChildren(list ?? el("p:sldIdLst"), ids)
  )
  return make(
    Opc.unlink(Opc.setXml(pkg, self.main, main), self.main, Arr.map(removed, (slide) => slide.path)),
    self.main
  )
}

// Sections list their slides by id too, in an extension
const removeFromSections = (element: Xml.Element, ids: ReadonlySet<string | undefined>): Xml.Element => {
  const mapped = mapChildren(element, (node) => removeFromSections(node, ids))
  const isRemoved = (node: Xml.Element | string) =>
    typeof node !== "string" && node.name === "p14:sldId" && ids.has(node.attributes.id)
  return Arr.some(mapped.children, isRemoved)
    ? withChildren(mapped, Arr.filter(mapped.children, (node) => !isRemoved(node)))
    : mapped
}

const addSlidePart = (pkg: Opc.Package, main: string, path: string, xml: Xml.Element): Opc.Package =>
  Opc.addPart(pkg, main, { path, type: "slide", contentType: slideType("slide"), xml })

const copySlide = (pkg: Opc.Package, main: string, from: string, to: string): Opc.Package =>
  // Notes and comments point back at their slide, so a copy cannot share them
  Opc.copyRelationships(addSlidePart(pkg, main, to, Opc.getXml(pkg, from)!), from, to, ["notesSlide", "comments"])

const notFound = (message: string) => OfficeError.make({ reason: NotFound.make({ message }) })

const addSlide = (pkg: Opc.Package, presentation: Presentation, slide: Slide, path: string): Opc.Package => {
  const layout = presentation.pipe(layoutsOf, Arr.filter((layout) => layout.name === slide.layout))[0]
  if (layout === undefined) {
    const names = presentation.pipe(layouts, Arr.join(", "))
    throw notFound(`There is no layout "${slide.layout}", only: ${names}`)
  }
  const fill = (
    kind: string,
    accepts: (shape: Xml.Element) => boolean,
    paragraphs: ReadonlyArray<RichText.Content> | undefined
  ): ReadonlyArray<(id: number) => Xml.Element> => {
    if (paragraphs === undefined) return []
    const placeholder = placeholderOf(Arr.filter(shapesOf(layout.xml), accepts)[0] ?? el("p:sp"))
    if (placeholder === undefined) throw notFound(`The layout "${slide.layout}" has no place for a ${kind}`)
    // Position and look come from the layout through the placeholder
    const { type, idx } = placeholder.attributes
    const reference = el("p:ph", { ...(type === undefined ? {} : { type }), ...(idx === undefined ? {} : { idx }) })
    return [
      (id) => shape(id, kind, el("p:cNvSpPr", {}, [el("a:spLocks", { noGrp: "1" })]), [reference], [], paragraphs)
    ]
  }
  let nextPkg = pkg
  const shapeMakers: Array<(id: number) => Xml.Element> = [
    ...fill("title", isTitle, slide.title === undefined ? undefined : [slide.title]),
    ...fill("body", isBody, slide.body)
  ]
  for (const item of slide.shapes ?? []) {
    if (item._tag === "Image") {
      const info = inspectImage(item.bytes)
      const height = item.height ?? item.width * (info.height / info.width)
      if (!Number.isFinite(item.width) || item.width <= 0 || !Number.isFinite(height) || height <= 0) {
        throw OfficeError.make({ reason: Unsupported.make({ message: "Image width and height must be positive" }) })
      }
      const [updated, relId] = Opc.addBinary(nextPkg, path, {
        prefix: "ppt/media/image",
        extension: info.extension,
        type: "image",
        contentType: info.contentType,
        bytes: item.bytes
      })
      nextPkg = updated
      const box = { x: item.x, y: item.y, width: item.width, height }
      const descr = item.alt === undefined ? {} : { descr: item.alt }
      shapeMakers.push((id) =>
        el("p:pic", {}, [
          el("p:nvPicPr", {}, [
            el("p:cNvPr", { id: String(id), name: `Picture ${id - 1}`, ...descr }),
            el("p:cNvPicPr", {}, [el("a:picLocks", { noChangeAspect: "1" })]),
            el("p:nvPr")
          ]),
          el("p:blipFill", {}, [
            el("a:blip", { "r:embed": relId }),
            el("a:stretch", {}, [el("a:fillRect")])
          ]),
          el("p:spPr", {}, [
            Theme.transform(box),
            el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])
          ])
        ])
      )
    } else if (item._tag === "Table") {
      const tbl = item
      const isTableCell = (c: RichText.Content | TableCell): c is TableCell => Predicate.isTagged(c, "TableCell")
      const maxPptxColSpan = 1024
      const maxPptxRowSpan = 100_000
      const maxPptxCoveredCells = 500_000
      const parsePptxSpan = (n: number | undefined, max: number): number => {
        if (n === undefined) return 1
        if (!Number.isFinite(n) || n > max) {
          throw OfficeError.make({
            reason: Unsupported.make({ message: `Table span must be a finite number <= ${max}, got ${n}` })
          })
        }
        return Math.max(1, Math.trunc(n))
      }
      const occupied = new Set<string>()
      let cols = Math.max(1, tbl.columnWidths?.length ?? 0)
      let coveredCount = 0
      let authoredCells = 0
      for (let r = 0; r < tbl.rows.length; r++) {
        const row = tbl.rows[r]!
        authoredCells += row.length
        let c = 0
        for (const entry of row) {
          while (occupied.has(`${r},${c}`)) c++
          const rawCs = isTableCell(entry) ? parsePptxSpan(entry.colSpan, maxPptxColSpan) : 1
          let cs = 1
          while (cs < rawCs && !occupied.has(`${r},${c + cs}`)) cs++
          const rs = isTableCell(entry)
            ? Num.clamp(parsePptxSpan(entry.rowSpan, maxPptxRowSpan), { minimum: 1, maximum: tbl.rows.length - r })
            : 1
          const addedCovered = rs * cs - 1
          if (addedCovered > maxPptxCoveredCells - coveredCount) {
            throw OfficeError.make({
              reason: Unsupported.make({
                message: `Table spans exceed the maximum covered cell limit (${maxPptxCoveredCells})`
              })
            })
          }
          coveredCount += addedCovered
          for (let dr = 0; dr < rs; dr++) {
            for (let dc = 0; dc < cs; dc++) {
              if (dr === 0 && dc === 0) continue
              occupied.add(`${r + dr},${c + dc}`)
            }
          }
          c += cs
          if (c > cols) cols = c
        }
      }
      if (tbl.rows.length > 0 && cols > Math.floor((authoredCells + maxPptxCoveredCells) / tbl.rows.length)) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message:
              `Table grid (${tbl.rows.length} rows x ${cols} columns) exceeds the maximum implicit padding limit (${maxPptxCoveredCells} cells)`
          })
        })
      }
      const colWidths = Arr.makeBy(cols, (c) => tbl.columnWidths?.[c] ?? tbl.width / cols)
      const rowHeight = tbl.rows.length > 0 ? tbl.height / tbl.rows.length : tbl.height
      const borderColor = tbl.borderColor ?? "CBD5E1"
      const cellBorder = (side: "lnL" | "lnR" | "lnT" | "lnB") =>
        el(`a:${side}`, { w: "6350" }, [el("a:solidFill", {}, [el("a:srgbClr", { val: borderColor })])])
      const covered = new Set<string>()
      const rowElements = Arr.map(tbl.rows, (row, rowIndex) => {
        const isHeader = tbl.header === true && rowIndex === 0
        const isStripe = !isHeader && tbl.stripeFill !== undefined &&
          (tbl.header === true ? rowIndex % 2 === 0 : rowIndex % 2 === 1)
        const defaultFill = isHeader ? (tbl.headerFill ?? "0F172A") : isStripe ? tbl.stripeFill : undefined
        const cells: Array<Xml.Element> = []
        let srcIndex = 0
        for (let c = 0; c < cols; c++) {
          const key = `${rowIndex},${c}`
          if (covered.has(key)) {
            const isVertical = covered.has(`v:${key}`)
            const isHorizontal = covered.has(`h:${key}`)
            const mergeAttrs: { readonly [name: string]: string } = {
              ...(isHorizontal ? { hMerge: "1" } : {}),
              ...(isVertical ? { vMerge: "1" } : {})
            }
            cells.push(
              el("a:tc", mergeAttrs, [
                el("a:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")]),
                el("a:tcPr", {}, [cellBorder("lnL"), cellBorder("lnR"), cellBorder("lnT"), cellBorder("lnB")])
              ])
            )
            continue
          }
          const rawEntry = row[srcIndex++] ?? ""
          const cellObj = isTableCell(rawEntry) ? rawEntry : undefined
          const rawContent: RichText.Content = cellObj === undefined ? (rawEntry as RichText.Content) : cellObj.content
          const maxCs = Num.clamp(parsePptxSpan(cellObj?.colSpan, maxPptxColSpan), { minimum: 1, maximum: cols - c })
          let colSpan = 1
          while (colSpan < maxCs && !covered.has(`${rowIndex},${c + colSpan}`)) colSpan++
          const rowSpan = Num.clamp(parsePptxSpan(cellObj?.rowSpan, maxPptxRowSpan), {
            minimum: 1,
            maximum: tbl.rows.length - rowIndex
          })
          for (let dr = 0; dr < rowSpan; dr++) {
            for (let dc = 0; dc < colSpan; dc++) {
              if (dr === 0 && dc === 0) continue
              const k = `${rowIndex + dr},${c + dc}`
              covered.add(k)
              if (dc > 0) covered.add(`h:${k}`)
              if (dr > 0) covered.add(`v:${k}`)
            }
          }
          const fill = cellObj?.fill ?? defaultFill
          const runs = Arr.map(RichText.toTexts(rawContent), (run) => ({
            ...run,
            bold: run.bold ?? cellObj?.bold ?? (isHeader ? true : undefined),
            color: run.color ?? cellObj?.color ?? (isHeader ? (tbl.headerColor ?? "FFFFFF") : undefined)
          }))
          const tcPrChildren = [
            cellBorder("lnL"),
            cellBorder("lnR"),
            cellBorder("lnT"),
            cellBorder("lnB"),
            ...(fill === undefined ? [] : [el("a:solidFill", {}, [el("a:srgbClr", { val: fill })])])
          ]
          const spanAttrs: { readonly [name: string]: string } = {
            ...(colSpan > 1 ? { gridSpan: String(colSpan) } : {}),
            ...(rowSpan > 1 ? { rowSpan: String(rowSpan) } : {})
          }
          cells.push(
            el("a:tc", spanAttrs, [
              el("a:txBody", {}, [
                el("a:bodyPr"),
                el("a:lstStyle"),
                paragraphElement(runs, cellObj?.align === undefined ? {} : { align: cellObj.align })
              ]),
              el("a:tcPr", { marL: "91440", marR: "91440", marT: "45720", marB: "45720", anchor: "ctr" }, tcPrChildren)
            ])
          )
        }
        return el("a:tr", { h: Theme.emu(rowHeight) }, cells)
      })
      shapeMakers.push((id) =>
        el("p:graphicFrame", {}, [
          el("p:nvGraphicFramePr", {}, [
            el("p:cNvPr", { id: String(id), name: `Table ${id - 1}` }),
            el("p:cNvGraphicFramePr", {}, [el("a:graphicFrameLocks", { noGrp: "1" })]),
            el("p:nvPr")
          ]),
          el("p:xfrm", {}, [
            el("a:off", { x: Theme.emu(tbl.x), y: Theme.emu(tbl.y) }),
            el("a:ext", { cx: Theme.emu(tbl.width), cy: Theme.emu(tbl.height) })
          ]),
          el("a:graphic", {}, [
            el("a:graphicData", { uri: "http://schemas.openxmlformats.org/drawingml/2006/table" }, [
              el("a:tbl", {}, [
                el("a:tblPr", { ...(tbl.header === true ? { firstRow: "1" } : {}), bandRow: "1" }),
                el("a:tblGrid", {}, Arr.map(colWidths, (w) => el("a:gridCol", { w: Theme.emu(w) }))),
                ...rowElements
              ])
            ])
          ])
        ])
      )
    } else {
      const box = item
      const prst = box.geometry ?? (box.rounded === true ? "roundRect" : "rect")
      const geometry = prst === "roundRect" && box.geometry === undefined
        ? el("a:prstGeom", { prst: "roundRect" }, [
          el("a:avLst", {}, [el("a:gd", { name: "adj", fmla: "val 5000" })])
        ])
        : el("a:prstGeom", { prst }, [el("a:avLst")])
      const alphaChildren = box.opacity === undefined
        ? []
        : [el("a:alpha", { val: String(Math.round(Num.clamp(box.opacity, { minimum: 0, maximum: 1 }) * 100_000)) })]
      const boxFill = box.fill === undefined
        ? el("a:noFill")
        : el("a:solidFill", {}, [el("a:srgbClr", { val: box.fill }, alphaChildren)])
      const line = box.border === undefined
        ? []
        : [
          el("a:ln", { w: String(Math.round((box.border.width ?? 1) * 12_700)) }, [
            el("a:solidFill", {}, [el("a:srgbClr", { val: box.border.color }, alphaChildren)])
          ])
        ]
      const xfrmBase = Theme.transform(box)
      const xfrm = box.rotation === undefined || box.rotation === 0
        ? xfrmBase
        : el("a:xfrm", { ...xfrmBase.attributes, rot: String(Math.round(box.rotation * 60_000)) }, xfrmBase.children)
      let linkRelId: string | undefined
      if (box.link !== undefined) {
        const [updated, relId] = Opc.relateExternal(nextPkg, path, "hyperlink", box.link)
        nextPkg = updated
        linkRelId = relId
      }
      const inset = box.padding === undefined ? undefined : Theme.emu(box.padding)
      const bodyAttributes: { readonly [name: string]: string } = {
        ...(inset === undefined ? {} : { lIns: inset, tIns: inset, rIns: inset, bIns: inset }),
        ...(box.valign === undefined
          ? {}
          : { anchor: box.valign === "top" ? "t" : box.valign === "middle" ? "ctr" : "b" })
      }
      const cNvPrChildren = linkRelId === undefined ? [] : [el("a:hlinkClick", { "r:id": linkRelId })]
      shapeMakers.push((id) =>
        shape(
          id,
          "text box",
          el("p:cNvSpPr", { txBox: "1" }),
          [],
          [xfrm, geometry, boxFill, ...line],
          box.paragraphs,
          bodyAttributes,
          { align: box.align, lineSpacing: box.lineSpacing, spaceAfter: box.spaceAfter },
          cNvPrChildren
        )
      )
    }
  }
  const background = slide.background === undefined
    ? []
    : [
      el("p:bg", {}, [
        el("p:bgPr", {}, [el("a:solidFill", {}, [el("a:srgbClr", { val: slide.background })]), el("a:effectLst")])
      ])
    ]
  const transition = slide.transition === undefined
    ? []
    : [
      el(
        "p:transition",
        slide.transition.speed === undefined ? {} : { spd: slide.transition.speed },
        [el(`p:${slide.transition.kind}`)]
      )
    ]
  const xml = el("p:sld", Theme.xmlns, [
    el("p:cSld", {}, [...background, Theme.shapeTree(Arr.map(shapeMakers, (make, index) => make(index + 2)))]),
    el("p:clrMapOvr", {}, [el("a:masterClrMapping")]),
    ...transition
  ])
  const withSlide = Opc.relate(addSlidePart(nextPkg, presentation.main, path, xml), path, "slideLayout", layout.path)
  return slide.notes === undefined ? withSlide : attachNotesPart(withSlide, path, slide.notes)
}

interface ParagraphOptions {
  readonly align?: "left" | "center" | "right" | undefined
  readonly lineSpacing?: number | undefined
  readonly spaceAfter?: number | undefined
}

const shape = (
  id: number,
  name: string,
  locks: Xml.Element,
  placeholder: ReadonlyArray<Xml.Element>,
  properties: ReadonlyArray<Xml.Element>,
  paragraphs: ReadonlyArray<RichText.Content>,
  bodyAttributes: { readonly [name: string]: string } = {},
  paragraphOptions: ParagraphOptions = {},
  cNvPrChildren: ReadonlyArray<Xml.Element> = []
): Xml.Element =>
  el("p:sp", {}, [
    el("p:nvSpPr", {}, [
      el("p:cNvPr", { id: String(id), name: `${Str.capitalize(name)} ${id - 1}` }, cNvPrChildren),
      locks,
      el("p:nvPr", {}, placeholder)
    ]),
    el("p:spPr", {}, properties),
    el("p:txBody", {}, [
      el("a:bodyPr", bodyAttributes),
      el("a:lstStyle"),
      ...Arr.map(paragraphs.length === 0 ? [""] : paragraphs, (content) => paragraphElement(content, paragraphOptions))
    ])
  ])

const paragraphElement = (content: RichText.Content, options: ParagraphOptions = {}): Xml.Element => {
  const align: { readonly [name: string]: string } = options.align === undefined
    ? {}
    : { algn: options.align === "left" ? "l" : options.align === "center" ? "ctr" : "r" }
  const children = [
    ...(options.lineSpacing === undefined
      ? []
      : [el("a:lnSpc", {}, [el("a:spcPct", { val: String(Math.round(options.lineSpacing * 100_000)) })])]),
    ...(options.spaceAfter === undefined
      ? []
      : [el("a:spcAft", {}, [el("a:spcPts", { val: String(Math.round(options.spaceAfter * 100)) })])])
  ]
  const pPr = Record.keys(align).length === 0 && children.length === 0 ? [] : [el("a:pPr", align, children)]
  return el(
    "a:p",
    {},
    [
      ...pPr,
      ...Arr.flatMap(RichText.toTexts(content), (run) => {
        const properties = el("a:rPr", {
          lang: "en-US",
          ...(run.size === undefined ? {} : { sz: String(Math.round(run.size * 100)) }),
          ...(run.bold === true ? { b: "1" } : {}),
          ...(run.italic === true ? { i: "1" } : {}),
          ...(run.underline === true ? { u: "sng" } : {}),
          ...(run.strike === true ? { strike: "sngStrike" } : {})
        }, [
          ...(run.color === undefined ? [] : [el("a:solidFill", {}, [el("a:srgbClr", { val: run.color })])]),
          ...(run.font === undefined ? [] : [el("a:latin", { typeface: run.font })])
        ])
        return pipe(
          Str.split("\n")(run.text),
          Arr.map((line) => el("a:r", {}, [properties, el("a:t", {}, [line])])),
          Arr.intersperse(el("a:br"))
        )
      })
    ]
  )
}

// -- bytes ------------------------------------------------------------------

/**
 * Marks a presentation (such as one opened from a `.potx` template) as a standard
 * `.pptx` presentation by updating its main content type.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const asPresentation = (self: Presentation): Presentation =>
  make(Opc.setContentType(self.package, self.main, slideType("presentation.main")), self.main)

/**
 * Reads a PowerPoint presentation.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Presentation, OfficeError> = Effect.fn(
  "Pptx.decode"
)(
  function*(bytes: Uint8Array) {
    const presentation = yield* openFile("Presentation", bytes, {
      root: "p:presentation",
      xmlns: "xmlns:p",
      namespace: Theme.presentation
    })
    const masters = Opc.related(presentation.package, presentation.main, "slideMaster")
    const core = corePropsPath(presentation.package)
    const pkg = yield* Opc.parseParts(presentation.package, [
      ...textParts(presentation),
      ...Arr.flatMap(masters, (path) => Opc.related(presentation.package, path, "slideLayout")),
      ...(core === undefined ? [] : [core])
    ])
    return make(pkg, presentation.main)
  }
)

/**
 * Writes a PowerPoint presentation.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Presentation): Effect.Effect<Uint8Array, OfficeError> => Opc.encode(self.package)
