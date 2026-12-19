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
import type * as Pipeable from "effect/Pipeable"
import * as Record from "effect/Record"
import * as Str from "effect/String"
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
 * Text at a fixed place on a slide, measured in inches from the top left.
 *
 * **Details**
 *
 * `fill` is a hex RGB background color, `padding` is in inches, `lineSpacing` is
 * a multiple of single spacing, and `spaceAfter` is in points.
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
  readonly fill?: string | undefined
  readonly border?: ShapeBorder | undefined
  readonly rounded?: boolean | undefined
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
  readonly rows: ReadonlyArray<ReadonlyArray<RichText.Content>>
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
}): Slide => ({ _tag: "Slide", layout, ...options })

/**
 * Creates a text box. Positions, sizes and padding are in inches.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const textBox = (
  box: {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly fill?: string | undefined
    readonly border?: ShapeBorder | undefined
    readonly rounded?: boolean | undefined
    readonly align?: "left" | "center" | "right" | undefined
    readonly valign?: "top" | "middle" | "bottom" | undefined
    readonly padding?: number | undefined
    readonly lineSpacing?: number | undefined
    readonly spaceAfter?: number | undefined
  },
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
  box: {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly header?: boolean | undefined
    readonly headerFill?: string | undefined
    readonly headerColor?: string | undefined
    readonly stripeFill?: string | undefined
    readonly borderColor?: string | undefined
    readonly columnWidths?: ReadonlyArray<number> | undefined
  },
  rows: ReadonlyArray<ReadonlyArray<RichText.Content>>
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
 * Lists the names of the layouts that slides can use.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const layouts = (presentation: Presentation): ReadonlyArray<string> =>
  presentation.pipe(layoutsOf, Arr.map((layout) => layout.name))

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
} = /*#__PURE__*/ dual(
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
} = /*#__PURE__*/ dual(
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
} = /*#__PURE__*/ dual(3, (self: Presentation, search: string, replacement: string): Presentation =>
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
      const cols = Math.max(1, tbl.columnWidths?.length ?? 0, ...Arr.map(tbl.rows, (r) => r.length))
      const colWidths = Arr.makeBy(cols, (c) => tbl.columnWidths?.[c] ?? tbl.width / cols)
      const rowHeight = tbl.rows.length > 0 ? tbl.height / tbl.rows.length : tbl.height
      const borderColor = tbl.borderColor ?? "CBD5E1"
      const cellBorder = (side: "lnL" | "lnR" | "lnT" | "lnB") =>
        el(`a:${side}`, { w: "6350" }, [el("a:solidFill", {}, [el("a:srgbClr", { val: borderColor })])])
      const rowElements = Arr.map(tbl.rows, (row, rowIndex) => {
        const isHeader = tbl.header === true && rowIndex === 0
        const isStripe = !isHeader && tbl.stripeFill !== undefined &&
          (tbl.header === true ? rowIndex % 2 === 0 : rowIndex % 2 === 1)
        const fill = isHeader ? (tbl.headerFill ?? "0F172A") : isStripe ? tbl.stripeFill : undefined
        const cells = Arr.makeBy(cols, (c) => {
          const raw = row[c] ?? ""
          const runs = Arr.map(RichText.toTexts(raw), (run) =>
            isHeader
              ? { ...run, bold: run.bold ?? true, color: run.color ?? (tbl.headerColor ?? "FFFFFF") }
              : run)
          const tcPrChildren = [
            cellBorder("lnL"),
            cellBorder("lnR"),
            cellBorder("lnT"),
            cellBorder("lnB"),
            ...(fill === undefined ? [] : [el("a:solidFill", {}, [el("a:srgbClr", { val: fill })])])
          ]
          return el("a:tc", {}, [
            el("a:txBody", {}, [
              el("a:bodyPr"),
              el("a:lstStyle"),
              paragraphElement(runs)
            ]),
            el("a:tcPr", { marL: "91440", marR: "91440", marT: "45720", marB: "45720", anchor: "ctr" }, tcPrChildren)
          ])
        })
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
      const geometry = box.rounded === true
        ? el("a:prstGeom", { prst: "roundRect" }, [
          el("a:avLst", {}, [el("a:gd", { name: "adj", fmla: "val 5000" })])
        ])
        : el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])
      const boxFill = box.fill === undefined
        ? el("a:noFill")
        : el("a:solidFill", {}, [el("a:srgbClr", { val: box.fill })])
      const line = box.border === undefined
        ? []
        : [
          el("a:ln", { w: String(Math.round((box.border.width ?? 1) * 12_700)) }, [
            el("a:solidFill", {}, [el("a:srgbClr", { val: box.border.color })])
          ])
        ]
      const inset = box.padding === undefined ? undefined : Theme.emu(box.padding)
      const bodyAttributes: { readonly [name: string]: string } = {
        ...(inset === undefined ? {} : { lIns: inset, tIns: inset, rIns: inset, bIns: inset }),
        ...(box.valign === undefined
          ? {}
          : { anchor: box.valign === "top" ? "t" : box.valign === "middle" ? "ctr" : "b" })
      }
      shapeMakers.push((id) =>
        shape(
          id,
          "text box",
          el("p:cNvSpPr", { txBox: "1" }),
          [],
          [Theme.transform(box), geometry, boxFill, ...line],
          box.paragraphs,
          bodyAttributes,
          { align: box.align, lineSpacing: box.lineSpacing, spaceAfter: box.spaceAfter }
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
  const xml = el("p:sld", Theme.xmlns, [
    el("p:cSld", {}, [...background, Theme.shapeTree(Arr.map(shapeMakers, (make, index) => make(index + 2)))]),
    el("p:clrMapOvr", {}, [el("a:masterClrMapping")])
  ])
  return Opc.relate(addSlidePart(nextPkg, presentation.main, path, xml), path, "slideLayout", layout.path)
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
  paragraphOptions: ParagraphOptions = {}
): Xml.Element =>
  el("p:sp", {}, [
    el("p:nvSpPr", {}, [
      el("p:cNvPr", { id: String(id), name: `${Str.capitalize(name)} ${id - 1}` }),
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
          ...(run.underline === true ? { u: "sng" } : {})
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
export const decode: (bytes: Uint8Array) => Effect.Effect<Presentation, OfficeError> = /*#__PURE__*/ Effect.fn(
  "Pptx.decode"
)(
  function*(bytes: Uint8Array) {
    const presentation = yield* openFile("Presentation", bytes, {
      root: "p:presentation",
      xmlns: "xmlns:p",
      namespace: Theme.presentation
    })
    const masters = Opc.related(presentation.package, presentation.main, "slideMaster")
    const pkg = yield* Opc.parseParts(presentation.package, [
      ...textParts(presentation),
      ...Arr.flatMap(masters, (path) => Opc.related(presentation.package, path, "slideLayout"))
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
