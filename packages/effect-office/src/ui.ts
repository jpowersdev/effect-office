/**
 * Host-agnostic `effect/ui` viewers for `@jpowersdev/effect-office` documents
 * and presentations, exported on the tree-shakeable `@jpowersdev/effect-office/ui`
 * subpath.
 *
 * **Details**
 *
 * Components and view helpers in this module build pure `effect/ui` `View.Node`
 * trees using host-agnostic element builders (`h.el`), semantic HTML/SVG tags,
 * ARIA attributes, and `data-office-*` hooks so applications can style them
 * freely and run them in the browser (`effect/ui/html`), on the server
 * (`HtmlServer`), or in Node tests (`effect/ui/testing`) without jsdom.
 *
 * @stability experimental
 * @since 0.14.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import type * as Xml from "effect/encoding/Xml"
import * as Exit from "effect/Exit"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import * as Component from "effect/ui/Component"
import * as UiSchema from "effect/ui/UiSchema"
import type * as View from "effect/ui/View"
import * as Document from "./Document.ts"
import { mathText } from "./internal/math.ts"
import { utf8Encode } from "./internal/text.ts"
import { parse as parseXml } from "./internal/xml.ts"
import * as Odp from "./Odp.ts"
import type { OfficeError } from "./OfficeError.ts"
import * as Pptx from "./Pptx.ts"

// ---------------------------------------------------------------------------
// Shared helpers
// ---------------------------------------------------------------------------

/**
 * Checks whether a link or image URL uses an allowed scheme or is relative.
 *
 * **Details**
 *
 * Strips ASCII control characters and whitespace before inspecting the scheme,
 * matching browser URL parsing so obfuscated `javascript:` URLs are rejected.
 * Allows relative URLs, `http:`, `https:`, `mailto:`, `tel:`, and `data:image/`
 * payloads for embedded images.
 *
 * @stability experimental
 * @category predicates
 * @since 0.14.0
 */
export const isSafeUrl = (url: string): boolean => {
  let cleaned = ""
  for (let i = 0; i < url.length; i++) {
    const code = Option.getOrElse(Str.charCodeAt(i)(url), () => 0)
    if (code > 0x20) cleaned += url[i]!
  }
  if (cleaned.length === 0) return false
  if (
    Str.startsWith("#")(cleaned) || Str.startsWith("/")(cleaned) || Str.startsWith("./")(cleaned) ||
    Str.startsWith("../")(cleaned)
  ) {
    return !Str.startsWith("//")(cleaned)
  }
  const schemeMatch = /^([a-z][a-z0-9+.-]*):/i.exec(cleaned)
  if (schemeMatch === null) return true
  const scheme = Str.toLowerCase(schemeMatch[1]!)
  if (scheme === "http" || scheme === "https" || scheme === "mailto" || scheme === "tel") return true
  if (scheme === "data") return /^data:image\/(png|jpeg|jpg|gif|webp|bmp|svg\+xml);/i.test(cleaned)
  return false
}

const stripXmlPrefix = (name: string): string =>
  Option.match(Str.indexOf(":")(name), {
    onNone: () => name,
    onSome: (colon) => Str.slice(colon + 1)(name)
  })

const sanitizeSvgAttributes = (attrs: Readonly<Record<string, string>>): Record<string, string> => {
  const out: Record<string, string> = {}
  for (const [key, value] of Rec.toEntries(attrs)) {
    const lower = Str.toLowerCase(key)
    if (Str.startsWith("on")(lower)) continue
    if (lower === "href" || lower === "xlink:href" || lower === "src") {
      if (!isSafeUrl(value)) continue
    }
    out[key] = value
  }
  return out
}

const xmlToViewNode = <Msg>(
  h: View.Helper<Msg, any>,
  node: Xml.Element | string
): View.Content<Msg> | undefined => {
  if (typeof node === "string") return h.text(node)
  const tag = stripXmlPrefix(node.name)
  if (Str.toLowerCase(tag) === "script") return undefined
  const attrs = sanitizeSvgAttributes(node.attributes)
  const children: Array<View.Content<Msg>> = []
  for (const child of node.children) {
    const converted = xmlToViewNode(h, child)
    if (converted !== undefined) children.push(converted)
  }
  return h.el(tag).attrs(attrs).children(children)
}

/**
 * Parses an SVG XML string into a host-agnostic `effect/ui` `View.Input` tree.
 *
 * **Details**
 *
 * Parses the SVG using `effect/encoding/Xml` and builds pure `h.el(...)` nodes
 * without `innerHTML`, stripping `<script>` elements, inline `on*` event
 * attributes, and unsafe URLs. Returns an empty `<svg>` placeholder if parsing
 * fails.
 *
 * @stability experimental
 * @category views
 * @since 0.14.0
 */
export const viewSvg = <Msg>(h: View.Helper<Msg, any>, svg: string): View.Content<Msg> => {
  const exit = Effect.runSyncExit(parseXml("slide.svg", utf8Encode(svg)))
  if (Exit.isFailure(exit)) return h.el("svg").attr("data-office-svg-invalid", "true")
  return xmlToViewNode(h, exit.value) ?? h.el("svg")
}

// ---------------------------------------------------------------------------
// ProseViewer
// ---------------------------------------------------------------------------

/**
 * Schema representing a portable {@link Document.Document} value in component props.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const DocumentSchema: Schema.Codec<Document.Document> = Schema.declare(
  (input): input is Document.Document =>
    typeof input === "object" && input !== null && "_tag" in input && input._tag === "SemanticDocument",
  { identifier: "SemanticDocument" }
)

const slugifyHeading = (text: string, index: number): string => {
  const base = pipe(
    Str.toLowerCase(text),
    Str.replace(/[^a-z0-9]+/g, "-"),
    Str.replace(/^-+|-+$/g, "")
  )
  return base.length > 0 ? `heading-${index}-${base}` : `heading-${index}`
}

const imageSource = (image: Document.Image): string | undefined => {
  if (image.bytes !== undefined) {
    const mime = image.mimeType ?? "image/png"
    return `data:${mime};base64,${Base64.encode(image.bytes)}`
  }
  return isSafeUrl(image.url) ? image.url : undefined
}

const renderInlines = <Msg>(
  h: View.Helper<Msg, any>,
  inlines: ReadonlyArray<Document.Inline>,
  footnotes: Array<ReadonlyArray<Document.Inline>>,
  onLinkClick?: (url: string) => Msg
): ReadonlyArray<View.Content<Msg>> =>
  Arr.map(inlines, (inline): View.Content<Msg> => {
    switch (inline._tag) {
      case "Text":
        return h.text(inline.text)
      case "Strong":
        return h.el("strong").children(renderInlines(h, inline.children, footnotes, onLinkClick))
      case "Emphasis":
        return h.el("em").children(renderInlines(h, inline.children, footnotes, onLinkClick))
      case "Underline":
        return h.el("u").children(renderInlines(h, inline.children, footnotes, onLinkClick))
      case "Strike":
        return h.el("del").children(renderInlines(h, inline.children, footnotes, onLinkClick))
      case "Superscript":
        return h.el("sup").children(renderInlines(h, inline.children, footnotes, onLinkClick))
      case "Subscript":
        return h.el("sub").children(renderInlines(h, inline.children, footnotes, onLinkClick))
      case "Code":
        return h.el("code").children(inline.code)
      case "HardBreak":
        return h.el("br")
      case "Math":
        return h.el("code").attr("data-office-math", "inline").children(mathText(inline.tex))
      case "Link": {
        const content = renderInlines(h, inline.children, footnotes, onLinkClick)
        if (!isSafeUrl(inline.url)) return h.el("span").attr("data-office-unsafe-link", "true").children(content)
        const base = h.el("a").attr("href", inline.url).attr("title", inline.title)
        return onLinkClick !== undefined
          ? base.on("click", onLinkClick(inline.url), { preventDefault: true }).children(content)
          : base.children(content)
      }
      case "Image": {
        const src = imageSource(inline)
        if (src === undefined) {
          return h.el("span").attr("data-office-image-alt", "true").children(inline.alt)
        }
        return h.el("img").attr("src", src).attr("alt", inline.alt).attr("title", inline.title)
      }
      case "Footnote": {
        const n = footnotes.push(inline.children)
        return h.el("sup").attr("data-office-footnote-ref", String(n)).children(`[${n}]`)
      }
    }
  })

const renderBlocks = <Msg>(
  h: View.Helper<Msg, any>,
  blocks: ReadonlyArray<Document.Block>,
  footnotes: Array<ReadonlyArray<Document.Inline>>,
  headingCounter: { value: number },
  onLinkClick?: (url: string) => Msg
): ReadonlyArray<View.Content<Msg>> =>
  Arr.map(blocks, (block): View.Content<Msg> => {
    switch (block._tag) {
      case "Heading": {
        const idx = ++headingCounter.value
        const id = slugifyHeading(Document.inlinesText(block.children), idx)
        return h.el(`h${block.level}`)
          .attr("id", id)
          .attr("data-office-heading-level", String(block.level))
          .children(renderInlines(h, block.children, footnotes, onLinkClick))
      }
      case "Paragraph":
        return h.el("p").children(renderInlines(h, block.children, footnotes, onLinkClick))
      case "CodeBlock":
        return h.el("pre").attr("data-language", block.language).children(
          h.el("code").attr("data-language", block.language).children(block.code)
        )
      case "MathBlock":
        return h.el("div").attr("data-office-math", "block").children(
          h.el("code").children(mathText(block.tex))
        )
      case "Blockquote":
        return h.el("blockquote")
          .attr("data-callout", block.callout)
          .children(renderBlocks(h, block.blocks, footnotes, headingCounter, onLinkClick))
      case "Rule":
        return h.el("hr")
      case "List": {
        const tag = block.ordered ? "ol" : "ul"
        const listEl = h.el(tag).attr(
          "start",
          block.ordered && block.start !== undefined ? String(block.start) : undefined
        )
        return listEl.children(
          Arr.map(block.items, (itemBlocks, i) => {
            const check = block.checked?.[i]
            const content = renderBlocks(h, itemBlocks, footnotes, headingCounter, onLinkClick)
            if (check === undefined) return h.el("li").children(content)
            return h.el("li")
              .attr("data-checked", String(check))
              .children(
                h.el("input")
                  .attr("type", "checkbox")
                  .attr("disabled", "true")
                  .attr("checked", check ? "true" : undefined),
                ...content
              )
          })
        )
      }
      case "Table": {
        const mergedTopLeft = new Map<string, Document.MergedCells>()
        const covered = new Set<string>()
        for (const area of block.merged ?? []) {
          mergedTopLeft.set(`${area.row}:${area.column}`, area)
          for (let r = area.row; r < area.row + area.rowSpan; r++) {
            for (let c = area.column; c < area.column + area.colSpan; c++) {
              if (r !== area.row || c !== area.column) covered.add(`${r}:${c}`)
            }
          }
        }
        const renderRow = (row: ReadonlyArray<ReadonlyArray<Document.Block>>, rowIndex: number, isHeader: boolean) => {
          const cells: Array<View.Content<Msg>> = []
          for (let col = 0; col < row.length; col++) {
            const key = `${rowIndex}:${col}`
            if (covered.has(key)) continue
            const area = mergedTopLeft.get(key)
            const cellTag = isHeader ? "th" : "td"
            const align = block.align[col]
            cells.push(
              h.el(cellTag)
                .attr("colspan", area !== undefined && area.colSpan > 1 ? String(area.colSpan) : undefined)
                .attr("rowspan", area !== undefined && area.rowSpan > 1 ? String(area.rowSpan) : undefined)
                .attr("data-align", align)
                .children(renderBlocks(h, row[col]!, footnotes, headingCounter, onLinkClick))
            )
          }
          return h.el("tr").children(cells)
        }
        const sections: Array<View.Content<Msg>> = []
        if (block.headers.length > 0) {
          sections.push(h.el("thead").children(renderRow(block.headers, 0, true)))
        }
        if (block.rows.length > 0) {
          sections.push(
            h.el("tbody").children(Arr.map(block.rows, (row, idx) => renderRow(row, idx + 1, false)))
          )
        }
        return h.el("table").children(sections)
      }
    }
  })

/**
 * Renders a {@link Document.Document} into a host-agnostic `effect/ui` `View.Node`.
 *
 * **Details**
 *
 * Folds every block and inline node of `document` into semantic HTML elements
 * (`h1`–`h6`, `p`, `pre`/`code`, `blockquote`, `ul`/`ol`/`li`, `table`, `hr`,
 * `a`, `img`, footnotes, and math). Unsafe URLs are neutralized and embedded
 * image bytes are emitted as `data:` URIs.
 *
 * @stability experimental
 * @category views
 * @since 0.14.0
 */
export const viewDocument = <Msg>(
  h: View.Helper<Msg, any>,
  document: Document.Document,
  options?: {
    readonly onLinkClick?: ((url: string) => Msg) | undefined
    readonly showMetadata?: boolean | undefined
  }
): View.Content<Msg> => {
  const footnotes: Array<ReadonlyArray<Document.Inline>> = []
  const headingCounter = { value: 0 }
  const children: Array<View.Content<Msg>> = []
  if (options?.showMetadata === true && document.metadata !== undefined) {
    const meta = document.metadata
    const metaItems: Array<View.Content<Msg>> = []
    if (meta.title !== undefined) metaItems.push(h.el("h1").attr("data-office-meta", "title").children(meta.title))
    if (meta.author !== undefined) metaItems.push(h.el("p").attr("data-office-meta", "author").children(meta.author))
    if (meta.description !== undefined) {
      metaItems.push(h.el("p").attr("data-office-meta", "description").children(meta.description))
    }
    if (metaItems.length > 0) children.push(h.el("header").attr("data-office-metadata", "true").children(metaItems))
  }
  children.push(...renderBlocks(h, document.blocks, footnotes, headingCounter, options?.onLinkClick))
  if (footnotes.length > 0) {
    children.push(
      h.el("section")
        .attr("data-office-footnotes", "true")
        .attr("aria-label", "Footnotes")
        .children(
          h.el("ol").children(
            Arr.map(footnotes, (inlines, i) =>
              h.el("li")
                .attr("data-office-footnote", String(i + 1))
                .children(renderInlines(h, inlines, [], options?.onLinkClick)))
          )
        )
    )
  }
  return h.el("article").attr("data-office-prose", "true").children(children)
}

/**
 * Messages handled by {@link ProseViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const ProseViewerMessage = UiSchema.TaggedEnum({
  ClickedHeading: { id: Schema.String, text: Schema.String, level: Schema.Finite },
  ClickedLink: { url: Schema.String }
})

/**
 * Events emitted by {@link ProseViewer} to its parent component.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const ProseViewerEvents = UiSchema.TaggedEnum({
  SelectedHeading: { id: Schema.String, text: Schema.String, level: Schema.Finite },
  ClickedLink: { url: Schema.String }
})

const collectOutline = (
  blocks: ReadonlyArray<Document.Block>,
  counter: { value: number },
  out: Array<{ readonly id: string; readonly text: string; readonly level: Document.HeadingLevel }>
): void => {
  for (const block of blocks) {
    if (block._tag === "Heading") {
      const idx = ++counter.value
      const text = Document.inlinesText(block.children)
      out.push({ id: slugifyHeading(text, idx), text, level: block.level })
    } else if (block._tag === "Blockquote") {
      collectOutline(block.blocks, counter, out)
    } else if (block._tag === "List") {
      for (const item of block.items) collectOutline(item, counter, out)
    } else if (block._tag === "Table") {
      for (const cell of block.headers) collectOutline(cell, counter, out)
      for (const row of block.rows) {
        for (const cell of row) collectOutline(cell, counter, out)
      }
    }
  }
}

/**
 * Host-agnostic `effect/ui` viewer component for any {@link Document.Document}
 * (Word, OpenDocument Text, Markdown, EPUB, HTML, or extracted PDF prose).
 *
 * **Details**
 *
 * Renders an optional interactive table-of-contents outline alongside the
 * formatted document body. Emits `SelectedHeading` when an outline entry is
 * clicked and `ClickedLink` when a hyperlink is activated.
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const ProseViewer = Component.define({
  name: "ProseViewer",
  props: Schema.Struct({
    document: DocumentSchema,
    showOutline: Schema.optional(Schema.Boolean),
    showMetadata: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    activeHeadingId: Schema.NullOr(Schema.String)
  }),
  message: ProseViewerMessage,
  events: ProseViewerEvents
}).make({
  init: () => ({ activeHeadingId: null }),
  update: ($, message) =>
    ProseViewerMessage.match(message, {
      ClickedHeading: ({ id, level, text }) =>
        $.set({ activeHeadingId: id }).emit(ProseViewerEvents.SelectedHeading({ id, text, level })),
      ClickedLink: ({ url }) => $.emit(ProseViewerEvents.ClickedLink({ url }))
    }),
  view: (h, model) => {
    const outline: Array<{ readonly id: string; readonly text: string; readonly level: Document.HeadingLevel }> = []
    if (h.props.showOutline === true) {
      collectOutline(h.props.document.blocks, { value: 0 }, outline)
    }
    const body = viewDocument(h, h.props.document, {
      showMetadata: h.props.showMetadata,
      onLinkClick: (url) => ProseViewerMessage.ClickedLink({ url })
    })
    return h.el("div").attr("data-office-prose-viewer", "true").children(
      outline.length > 0
        ? h.el("nav").attr("aria-label", "Table of contents").attr("data-office-outline", "true").children(
          h.el("ul").children(
            Arr.map(outline, (entry) => {
              const active = model.activeHeadingId === entry.id
              return h.el("li")
                .key(entry.id)
                .attr("data-level", String(entry.level))
                .children(
                  h.el("button")
                    .attr("type", "button")
                    .attr("aria-current", active ? "location" : undefined)
                    .attr("data-active", active ? "true" : undefined)
                    .on("click", ProseViewerMessage.ClickedHeading(entry))
                    .children(entry.text)
                )
            })
          )
        )
        : undefined,
      body
    )
  }
})

// ---------------------------------------------------------------------------
// SlideViewer
// ---------------------------------------------------------------------------

/**
 * Schema for one pre-rendered slide passed to {@link SlideViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const SlideEntrySchema = Schema.Struct({
  svg: Schema.String,
  width: Schema.Finite,
  height: Schema.Finite,
  title: Schema.optional(Schema.String),
  notes: Schema.optional(Schema.String),
  problems: Schema.String.pipe(Schema.Array, Schema.optional)
})

/**
 * One pre-rendered slide entry consumed by {@link SlideViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type SlideEntry = typeof SlideEntrySchema.Type

/**
 * Renders every slide of a PowerPoint ({@link Pptx.Presentation}) into
 * {@link SlideEntry} values ready for {@link SlideViewer}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const slidesFromPptx = <E = never, R = never>(
  deck: Pptx.Presentation,
  options?: Pptx.SvgOptions<E, R>
): Effect.Effect<ReadonlyArray<SlideEntry>, OfficeError | E, R> =>
  Effect.gen(function*() {
    const nodes = Pptx.nodes(deck)
    const out: Array<SlideEntry> = []
    for (let i = 0; i < nodes.length; i++) {
      const node = nodes[i]!
      const drawn = yield* Pptx.svg(deck, node, options)
      const slideNotes = Pptx.notes(deck, node)
      out.push({
        svg: drawn.svg,
        width: drawn.width,
        height: drawn.height,
        title: `Slide ${i + 1}`,
        ...(slideNotes !== undefined && slideNotes.length > 0 ? { notes: slideNotes } : {}),
        ...(drawn.problems.length > 0 ? { problems: drawn.problems } : {})
      })
    }
    return out
  })

/**
 * Renders every slide of an OpenDocument Presentation ({@link Odp.Presentation})
 * into {@link SlideEntry} values ready for {@link SlideViewer}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const slidesFromOdp = <E = never, R = never>(
  deck: Odp.Presentation,
  options?: Odp.SvgOptions<E, R>
): Effect.Effect<ReadonlyArray<SlideEntry>, OfficeError | E, R> =>
  Effect.gen(function*() {
    const nodes = Odp.nodes(deck)
    const out: Array<SlideEntry> = []
    for (let i = 0; i < nodes.length; i++) {
      const node = nodes[i]!
      const drawn = yield* Odp.svg(deck, node, options)
      const slideNotes = Odp.notes(deck, node)
      out.push({
        svg: drawn.svg,
        width: drawn.width,
        height: drawn.height,
        title: `Slide ${i + 1}`,
        ...(slideNotes !== undefined && slideNotes.length > 0 ? { notes: slideNotes } : {}),
        ...(drawn.problems.length > 0 ? { problems: drawn.problems } : {})
      })
    }
    return out
  })

/**
 * Messages handled by {@link SlideViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const SlideViewerMessage = UiSchema.TaggedEnum({
  GoTo: { index: Schema.Finite },
  Prev: {},
  Next: {},
  First: {},
  Last: {},
  ToggleNotes: {},
  KeyDown: { key: Schema.String }
})

/**
 * Events emitted by {@link SlideViewer} to its parent component.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const SlideViewerEvents = UiSchema.TaggedEnum({
  ChangedSlide: { index: Schema.Finite }
})

const clampSlideIndex = (index: number, count: number): number =>
  count <= 0 ? 0 : Num.clamp({ minimum: 0, maximum: count - 1 })(Math.trunc(index))

/**
 * Host-agnostic `effect/ui` viewer component for rendered presentation slides
 * ({@link slidesFromPptx} or {@link slidesFromOdp}).
 *
 * **Details**
 *
 * Renders the active slide's SVG as pure `View.Node` elements via
 * {@link viewSvg}, provides previous/next toolbar buttons, keyboard navigation
 * (`ArrowLeft`/`ArrowRight`/`Home`/`End`/`PageUp`/`PageDown`), optional slide
 * thumbnails, speaker notes, and drawing problem notices.
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const SlideViewer = Component.define({
  name: "SlideViewer",
  props: Schema.Struct({
    slides: Schema.Array(SlideEntrySchema),
    initialSlide: Schema.optional(Schema.Finite),
    showNotes: Schema.optional(Schema.Boolean),
    showThumbnails: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    index: Schema.Finite,
    showNotes: Schema.Boolean
  }),
  message: SlideViewerMessage,
  events: SlideViewerEvents
}).make({
  init: ($) => ({
    index: clampSlideIndex($.props.initialSlide ?? 0, $.props.slides.length),
    showNotes: $.props.showNotes ?? false
  }),
  update: ($, message) => {
    const count = $.props.slides.length
    const moveTo = (target: number) => {
      const next = clampSlideIndex(target, count)
      if (next === $.model.index) return $.model
      return $.set({ ...$.model, index: next }).emit(SlideViewerEvents.ChangedSlide({ index: next }))
    }
    return SlideViewerMessage.match(message, {
      GoTo: ({ index }) => moveTo(index),
      Prev: () => moveTo($.model.index - 1),
      Next: () => moveTo($.model.index + 1),
      First: () => moveTo(0),
      Last: () => moveTo(count - 1),
      ToggleNotes: () => ({ ...$.model, showNotes: !$.model.showNotes }),
      KeyDown: ({ key }) => {
        if (key === "ArrowRight" || key === "ArrowDown" || key === "PageDown") return moveTo($.model.index + 1)
        if (key === "ArrowLeft" || key === "ArrowUp" || key === "PageUp") return moveTo($.model.index - 1)
        if (key === "Home") return moveTo(0)
        if (key === "End") return moveTo(count - 1)
        return $.model
      }
    })
  },
  view: (h, model) => {
    const slides = h.props.slides
    const count = slides.length
    const index = clampSlideIndex(model.index, count)
    const current = slides[index]
    const hasNotes = current?.notes !== undefined && current.notes.length > 0
    return h.el("section")
      .attr("data-office-slide-viewer", "true")
      .attr("tabindex", "0")
      .attr("aria-label", "Slide viewer")
      .on(
        "keydown",
        (e: unknown) =>
          typeof e === "object" && e !== null && "key" in e && typeof e.key === "string"
            ? SlideViewerMessage.KeyDown({ key: e.key })
            : undefined
      )
      .children(
        h.el("div").attr("role", "toolbar").attr("data-office-slide-toolbar", "true").children(
          h.el("button")
            .attr("type", "button")
            .attr("disabled", index <= 0 ? "true" : undefined)
            .on("click", SlideViewerMessage.Prev())
            .children("Previous"),
          h.el("span").attr("data-office-slide-counter", "true").children(
            count === 0 ? "0 / 0" : `${index + 1} / ${count}`
          ),
          h.el("button")
            .attr("type", "button")
            .attr("disabled", index >= count - 1 ? "true" : undefined)
            .on("click", SlideViewerMessage.Next())
            .children("Next"),
          hasNotes
            ? h.el("button")
              .attr("type", "button")
              .attr("aria-pressed", model.showNotes ? "true" : "false")
              .on("click", SlideViewerMessage.ToggleNotes())
              .children(model.showNotes ? "Hide notes" : "Show notes")
            : undefined
        ),
        current !== undefined
          ? h.el("figure")
            .attr("data-office-slide-stage", "true")
            .attr("data-slide-index", String(index))
            .children(viewSvg(h, current.svg))
          : h.el("p").attr("data-office-slide-empty", "true").children("No slides"),
        current !== undefined && current.problems !== undefined && current.problems.length > 0
          ? h.el("div").attr("role", "status").attr("data-office-slide-problems", "true").children(
            Arr.map(current.problems, (problem, i) => h.el("p").key(`p-${i}`).children(problem))
          )
          : undefined,
        hasNotes && model.showNotes
          ? h.el("aside").attr("data-office-slide-notes", "true").attr("aria-label", "Speaker notes").children(
            current.notes
          )
          : undefined,
        h.props.showThumbnails === true && count > 0
          ? h.el("nav").attr("aria-label", "Slides").attr("data-office-slide-thumbnails", "true").children(
            Arr.map(slides, (slide, i) => {
              const active = i === index
              return h.el("button")
                .key(`slide-${i}`)
                .attr("type", "button")
                .attr("aria-current", active ? "true" : undefined)
                .attr("data-active", active ? "true" : undefined)
                .on("click", SlideViewerMessage.GoTo({ index: i }))
                .children(slide.title ?? `Slide ${i + 1}`)
            })
          )
          : undefined
      )
  }
})
