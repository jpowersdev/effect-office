/**
 * Host-agnostic `effect/ui` viewers for `@jpowersdev/effect-office` prose
 * documents, presentations, workbooks, emails, calendars, and contacts,
 * exported on the tree-shakeable `@jpowersdev/effect-office/ui` subpath.
 *
 * **Details**
 *
 * Components and view helpers in this module build pure `effect/ui` `View.Content`
 * trees using host-agnostic element builders (`h.el`), semantic HTML/SVG tags,
 * ARIA attributes, and `data-office-*` hooks so applications can style them
 * freely and run them in the browser (`effect/ui/html`), on the server
 * (`HtmlServer`), or in Node tests (`effect/ui/testing`) without jsdom.
 *
 * @stability experimental
 * @since 0.14.0
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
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
import * as Convert from "./Convert.ts"
import * as Document from "./Document.ts"
import * as Eml from "./Eml.ts"
import * as Ical from "./Ical.ts"
import { columnName, formatAddress, tryParseAddress } from "./internal/cells.ts"
import { mathText } from "./internal/math.ts"
import { utf8Encode } from "./internal/text.ts"
import { parse as parseXml } from "./internal/xml.ts"
import type * as Mbox from "./Mbox.ts"
import * as Odp from "./Odp.ts"
import * as Ods from "./Ods.ts"
import type { OfficeError } from "./OfficeError.ts"
import * as Pptx from "./Pptx.ts"
import * as Vcard from "./Vcard.ts"
import * as Xlsx from "./Xlsx.ts"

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
  EditNotesDraft: { notes: Schema.String },
  SaveNotes: {},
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
  ChangedSlide: { index: Schema.Finite },
  EditedNotes: { index: Schema.Finite, notes: Schema.String }
})

const clampSlideIndex = (index: number, count: number): number =>
  count <= 0 ? 0 : Num.clamp({ minimum: 0, maximum: count - 1 })(Math.trunc(index))

/**
 * Host-agnostic `effect/ui` viewer component for rendered presentation slides
 * ({@link slidesFromPptx} or {@link slidesFromOdp}).
 *
 * **Details**
 *
 * Renders the active slide's SVG as pure `View.Content` elements via
 * {@link viewSvg}, provides previous/next toolbar buttons, keyboard navigation
 * (`ArrowLeft`/`ArrowRight`/`Home`/`End`/`PageUp`/`PageDown`), optional slide
 * thumbnails, speaker notes (with opt-in `editableNotes`), and drawing problem
 * notices.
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
    showThumbnails: Schema.optional(Schema.Boolean),
    editableNotes: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    index: Schema.Finite,
    showNotes: Schema.Boolean,
    notesDraft: Schema.NullOr(Schema.String)
  }),
  message: SlideViewerMessage,
  events: SlideViewerEvents
}).make({
  init: ($) => ({
    index: clampSlideIndex($.props.initialSlide ?? 0, $.props.slides.length),
    showNotes: $.props.showNotes ?? false,
    notesDraft: null
  }),
  update: ($, message) => {
    const count = $.props.slides.length
    const moveTo = (target: number) => {
      const next = clampSlideIndex(target, count)
      if (next === $.model.index) return $.model
      return $.set({ ...$.model, index: next, notesDraft: null }).emit(SlideViewerEvents.ChangedSlide({ index: next }))
    }
    return SlideViewerMessage.match(message, {
      GoTo: ({ index }) => moveTo(index),
      Prev: () => moveTo($.model.index - 1),
      Next: () => moveTo($.model.index + 1),
      First: () => moveTo(0),
      Last: () => moveTo(count - 1),
      ToggleNotes: () => ({ ...$.model, showNotes: !$.model.showNotes }),
      EditNotesDraft: ({ notes }) => ({ ...$.model, notesDraft: notes }),
      SaveNotes: () => {
        const index = clampSlideIndex($.model.index, count)
        const current = $.props.slides[index]
        if (current === undefined) return $.model
        const notes = $.model.notesDraft ?? current.notes ?? ""
        return $.set({ ...$.model, notesDraft: null }).emit(SlideViewerEvents.EditedNotes({ index, notes }))
      },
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
    const editableNotes = h.props.editableNotes === true
    const hasNotes = current?.notes !== undefined && current.notes.length > 0
    const showNotesButton = hasNotes || (editableNotes && current !== undefined)
    const draftNotes = model.notesDraft ?? current?.notes ?? ""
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
          showNotesButton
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
        current !== undefined && model.showNotes && (hasNotes || editableNotes)
          ? h.el("aside").attr("data-office-slide-notes", "true").attr("aria-label", "Speaker notes").children(
            editableNotes
              ? h.el("div").attr("data-office-slide-notes-editor-wrap", "true").children(
                h.el("textarea")
                  .attr("aria-label", "Edit speaker notes")
                  .attr("data-office-slide-notes-editor", "true")
                  .attr("value", draftNotes)
                  .on(
                    "input",
                    (e: unknown) =>
                      typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                        ? SlideViewerMessage.EditNotesDraft({ notes: e.value })
                        : undefined
                  ),
                h.el("button")
                  .attr("type", "button")
                  .on("click", SlideViewerMessage.SaveNotes())
                  .children("Save notes")
              )
              : current.notes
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

// ---------------------------------------------------------------------------
// WorkbookViewer
// ---------------------------------------------------------------------------

/**
 * Schema for one cell in a {@link WorkbookSheet}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const WorkbookCellSchema = Schema.Struct({
  display: Schema.String,
  formula: Schema.optional(Schema.String),
  type: Schema.optional(Schema.Literals(["string", "number", "boolean", "date", "error", "empty"]))
})

/**
 * One cell entry rendered by {@link WorkbookViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type WorkbookCell = typeof WorkbookCellSchema.Type

/**
 * Schema for one worksheet passed to {@link WorkbookViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const WorkbookSheetSchema = Schema.Struct({
  name: Schema.String,
  rows: WorkbookCellSchema.pipe(Schema.Array, Schema.Array),
  merged: Schema.String.pipe(Schema.Array, Schema.optional)
})

/**
 * One worksheet entry consumed by {@link WorkbookViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type WorkbookSheet = typeof WorkbookSheetSchema.Type

const classifyCellValue = (value: unknown): WorkbookCell => {
  if (value === null || value === undefined) return { display: "", type: "empty" }
  if (typeof value === "string") return { display: value, type: "string" }
  if (typeof value === "number") return { display: String(value), type: "number" }
  if (typeof value === "boolean") return { display: value ? "TRUE" : "FALSE", type: "boolean" }
  if (value instanceof Date) return { display: value.toISOString(), type: "date" }
  if (typeof value === "object" && "_tag" in value && value._tag === "CellError" && "code" in value) {
    return { display: typeof value.code === "string" ? value.code : "#ERROR", type: "error" }
  }
  return { display: "", type: "empty" }
}

/**
 * Extracts {@link WorkbookSheet} entries from an Excel ({@link Xlsx.Workbook})
 * for {@link WorkbookViewer}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const sheetsFromXlsx = (workbook: Xlsx.Workbook): ReadonlyArray<WorkbookSheet> =>
  workbook.pipe(
    Xlsx.sheetNames,
    Arr.map((name) => {
      const rawRows = Xlsx.rows(workbook, name)
      const formulaMap = new Map<string, string>()
      for (const c of Xlsx.cells(workbook, name)) {
        if (c.formula !== undefined) formulaMap.set(c.address, c.formula)
      }
      const maxCols = Arr.reduce(rawRows, 0, (acc, row) => Math.max(acc, row.length))
      const rows: Array<ReadonlyArray<WorkbookCell>> = Arr.map(rawRows, (row, rIdx) => {
        const out: Array<WorkbookCell> = []
        for (let cIdx = 0; cIdx < maxCols; cIdx++) {
          const addr = formatAddress(cIdx + 1, rIdx + 1)
          const base = classifyCellValue(row[cIdx])
          const f = formulaMap.get(addr)
          const formatted = Xlsx.text(workbook, name, addr)
          out.push({
            ...base,
            display: formatted ?? base.display,
            ...(f !== undefined ? { formula: f } : {})
          })
        }
        return out
      })
      const merged = Xlsx.mergedCells(workbook, name)
      return {
        name,
        rows,
        ...(merged.length > 0 ? { merged } : {})
      }
    })
  )

/**
 * Extracts {@link WorkbookSheet} entries from an OpenDocument Spreadsheet
 * ({@link Ods.Workbook}) for {@link WorkbookViewer}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const sheetsFromOds = (workbook: Ods.Workbook): ReadonlyArray<WorkbookSheet> =>
  workbook.pipe(
    Ods.sheetNames,
    Arr.map((name) => {
      const rawRows = Ods.rows(workbook, name)
      const formulaMap = new Map<string, string>()
      for (const entry of Ods.formulas(workbook, name)) {
        formulaMap.set(formatAddress(entry.col, entry.row), entry.formula)
      }
      const maxCols = Arr.reduce(rawRows, 0, (acc, row) => Math.max(acc, row.length))
      const rows: Array<ReadonlyArray<WorkbookCell>> = Arr.map(rawRows, (row, rIdx) => {
        const out: Array<WorkbookCell> = []
        for (let cIdx = 0; cIdx < maxCols; cIdx++) {
          const addr = formatAddress(cIdx + 1, rIdx + 1)
          const base = classifyCellValue(row[cIdx])
          const f = formulaMap.get(addr)
          out.push({
            ...base,
            ...(f !== undefined ? { formula: f } : {})
          })
        }
        return out
      })
      const merged = Ods.mergedCells(workbook, name)
      return {
        name,
        rows,
        ...(merged.length > 0 ? { merged } : {})
      }
    })
  )

const parseMergeRanges = (merged: ReadonlyArray<string> | undefined) => {
  const topLeft = new Map<string, { readonly rowSpan: number; readonly colSpan: number }>()
  const covered = new Set<string>()
  for (const ref of merged ?? []) {
    const parts = Str.split(":")(ref)
    if (parts.length !== 2) continue
    const start = tryParseAddress(parts[0]!)
    const end = tryParseAddress(parts[1]!)
    if (start === undefined || end === undefined) continue
    const r0 = Math.min(start.row, end.row) - 1
    const r1 = Math.max(start.row, end.row) - 1
    const c0 = Math.min(start.column, end.column) - 1
    const c1 = Math.max(start.column, end.column) - 1
    topLeft.set(`${r0}:${c0}`, { rowSpan: r1 - r0 + 1, colSpan: c1 - c0 + 1 })
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        if (r !== r0 || c !== c0) covered.add(`${r}:${c}`)
      }
    }
  }
  return { topLeft, covered }
}

/**
 * Messages handled by {@link WorkbookViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const WorkbookViewerMessage = UiSchema.TaggedEnum({
  SelectSheet: { index: Schema.Finite },
  SelectCell: { row: Schema.Finite, col: Schema.Finite },
  EditCellDraft: { value: Schema.String },
  CommitCell: {}
})

/**
 * Events emitted by {@link WorkbookViewer} to its parent component.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const WorkbookViewerEvents = UiSchema.TaggedEnum({
  SelectedSheet: { index: Schema.Finite, name: Schema.String },
  SelectedCell: {
    sheet: Schema.String,
    address: Schema.String,
    row: Schema.Finite,
    col: Schema.Finite,
    display: Schema.String,
    formula: Schema.optional(Schema.String)
  },
  EditedCell: {
    sheet: Schema.String,
    address: Schema.String,
    row: Schema.Finite,
    col: Schema.Finite,
    value: Schema.String
  }
})

/**
 * Host-agnostic `effect/ui` viewer component for spreadsheets
 * ({@link sheetsFromXlsx} or {@link sheetsFromOds}).
 *
 * **Details**
 *
 * Renders sheet tabs, an active-cell formula/value bar (editable when
 * `editable: true`), and a semantic grid with column letters, row numbers, and
 * merged cell spans. Emits `SelectedSheet`, `SelectedCell`, and `EditedCell`.
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const WorkbookViewer = Component.define({
  name: "WorkbookViewer",
  props: Schema.Struct({
    sheets: Schema.Array(WorkbookSheetSchema),
    initialSheet: Schema.optional(Schema.Finite),
    editable: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    sheetIndex: Schema.Finite,
    activeRow: Schema.NullOr(Schema.Finite),
    activeCol: Schema.NullOr(Schema.Finite),
    cellDraft: Schema.NullOr(Schema.String)
  }),
  message: WorkbookViewerMessage,
  events: WorkbookViewerEvents
}).make({
  init: ($) => ({
    sheetIndex: clampSlideIndex($.props.initialSheet ?? 0, $.props.sheets.length),
    activeRow: null,
    activeCol: null,
    cellDraft: null
  }),
  update: ($, message) =>
    WorkbookViewerMessage.match(message, {
      SelectSheet: ({ index }) => {
        const next = clampSlideIndex(index, $.props.sheets.length)
        const sheet = $.props.sheets[next]
        if (sheet === undefined) return $.model
        return $.set({ sheetIndex: next, activeRow: null, activeCol: null, cellDraft: null }).emit(
          WorkbookViewerEvents.SelectedSheet({ index: next, name: sheet.name })
        )
      },
      SelectCell: ({ col, row }) => {
        const sheet = $.props.sheets[clampSlideIndex($.model.sheetIndex, $.props.sheets.length)]
        if (sheet === undefined) return $.model
        const cell = sheet.rows[row]?.[col] ?? { display: "", type: "empty" as const }
        const address = formatAddress(col + 1, row + 1)
        const initialDraft = cell.formula !== undefined ? `=${cell.formula}` : cell.display
        return $.set({ ...$.model, activeRow: row, activeCol: col, cellDraft: initialDraft }).emit(
          WorkbookViewerEvents.SelectedCell({
            sheet: sheet.name,
            address,
            row,
            col,
            display: cell.display,
            ...(cell.formula !== undefined ? { formula: cell.formula } : {})
          })
        )
      },
      EditCellDraft: ({ value }) => ({ ...$.model, cellDraft: value }),
      CommitCell: () => {
        const sheet = $.props.sheets[clampSlideIndex($.model.sheetIndex, $.props.sheets.length)]
        if (sheet === undefined || $.model.activeRow === null || $.model.activeCol === null) return $.model
        const row = $.model.activeRow
        const col = $.model.activeCol
        const address = formatAddress(col + 1, row + 1)
        const value = $.model.cellDraft ?? ""
        return $.emit(WorkbookViewerEvents.EditedCell({ sheet: sheet.name, address, row, col, value }))
      }
    }),
  view: (h, model) => {
    const sheets = h.props.sheets
    const sheetIndex = clampSlideIndex(model.sheetIndex, sheets.length)
    const sheet = sheets[sheetIndex]
    const colCount = sheet === undefined ? 0 : Arr.reduce(sheet.rows, 0, (acc, r) => Math.max(acc, r.length))
    const activeCell = sheet !== undefined && model.activeRow !== null && model.activeCol !== null
      ? sheet.rows[model.activeRow]?.[model.activeCol]
      : undefined
    const activeAddress = model.activeRow !== null && model.activeCol !== null
      ? formatAddress(model.activeCol + 1, model.activeRow + 1)
      : undefined
    const activeFormulaText = activeCell?.formula !== undefined ? `=${activeCell.formula}` : (activeCell?.display ?? "")
    const merges = parseMergeRanges(sheet?.merged)
    const colHeaders: Array<View.Content<typeof WorkbookViewerMessage.Type>> = [
      h.el("th").attr("scope", "col").attr("data-office-corner", "true")
    ]
    for (let c = 0; c < colCount; c++) {
      colHeaders.push(h.el("th").key(`col-${c}`).attr("scope", "col").children(columnName(c + 1)))
    }
    return h.el("section").attr("data-office-workbook-viewer", "true").attr("aria-label", "Workbook viewer").children(
      sheets.length > 0
        ? h.el("div").attr("role", "tablist").attr("data-office-sheet-tabs", "true").children(
          Arr.map(sheets, (s, i) => {
            const active = i === sheetIndex
            return h.el("button")
              .key(`sheet-${i}`)
              .attr("type", "button")
              .attr("role", "tab")
              .attr("aria-selected", active ? "true" : "false")
              .attr("data-active", active ? "true" : undefined)
              .on("click", WorkbookViewerMessage.SelectSheet({ index: i }))
              .children(s.name)
          })
        )
        : undefined,
      activeAddress !== undefined
        ? h.el("div").attr("data-office-formula-bar", "true").children(
          h.el("span").attr("data-office-cell-address", "true").children(activeAddress),
          h.props.editable === true
            ? h.el("div").attr("data-office-cell-editor-wrap", "true").children(
              h.el("input")
                .attr("type", "text")
                .attr("aria-label", `Edit cell ${activeAddress}`)
                .attr("data-office-cell-editor", "true")
                .attr("value", model.cellDraft ?? activeFormulaText)
                .on(
                  "input",
                  (e: unknown) =>
                    typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                      ? WorkbookViewerMessage.EditCellDraft({ value: e.value })
                      : undefined
                ),
              h.el("button")
                .attr("type", "button")
                .on("click", WorkbookViewerMessage.CommitCell())
                .children("Apply")
            )
            : h.el("code").attr("data-office-cell-formula", "true").children(activeFormulaText)
        )
        : undefined,
      sheet !== undefined && sheet.rows.length > 0
        ? h.el("table").attr("role", "grid").attr("data-office-workbook-grid", "true").children(
          h.el("thead").children(h.el("tr").children(colHeaders)),
          h.el("tbody").children(
            Arr.map(sheet.rows, (row, rIdx) => {
              const cells: Array<View.Content<typeof WorkbookViewerMessage.Type>> = [
                h.el("th").attr("scope", "row").children(String(rIdx + 1))
              ]
              for (let cIdx = 0; cIdx < colCount; cIdx++) {
                const key = `${rIdx}:${cIdx}`
                if (merges.covered.has(key)) continue
                const span = merges.topLeft.get(key)
                const cell = row[cIdx] ?? { display: "", type: "empty" as const }
                const active = model.activeRow === rIdx && model.activeCol === cIdx
                cells.push(
                  h.el("td")
                    .key(`cell-${rIdx}-${cIdx}`)
                    .attr("colspan", span !== undefined && span.colSpan > 1 ? String(span.colSpan) : undefined)
                    .attr("rowspan", span !== undefined && span.rowSpan > 1 ? String(span.rowSpan) : undefined)
                    .attr("data-cell-type", cell.type)
                    .attr("aria-selected", active ? "true" : undefined)
                    .attr("data-active", active ? "true" : undefined)
                    .on("click", WorkbookViewerMessage.SelectCell({ row: rIdx, col: cIdx }))
                    .children(cell.display)
                )
              }
              return h.el("tr").key(`row-${rIdx}`).children(cells)
            })
          )
        )
        : h.el("p").attr("data-office-workbook-empty", "true").children("No sheets")
    )
  }
})

// ---------------------------------------------------------------------------
// EmailViewer
// ---------------------------------------------------------------------------

/**
 * Schema for an email attachment summary in {@link EmailEntry}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const EmailAttachmentSchema = Schema.Struct({
  filename: Schema.String,
  contentType: Schema.String,
  size: Schema.Finite
})

/**
 * Attachment metadata displayed by {@link EmailViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type EmailAttachment = typeof EmailAttachmentSchema.Type

/**
 * Schema for one email message passed to {@link EmailViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const EmailEntrySchema = Schema.Struct({
  id: Schema.String,
  subject: Schema.String,
  from: Schema.optional(Schema.String),
  to: Schema.optional(Schema.String),
  cc: Schema.optional(Schema.String),
  date: Schema.optional(Schema.String),
  text: Schema.optional(Schema.String),
  htmlDocument: Schema.optional(DocumentSchema),
  attachments: EmailAttachmentSchema.pipe(Schema.Array, Schema.optional),
  isSigned: Schema.optional(Schema.Boolean),
  isEncrypted: Schema.optional(Schema.Boolean)
})

/**
 * One email message entry consumed by {@link EmailViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type EmailEntry = typeof EmailEntrySchema.Type

/**
 * Extracts an {@link EmailEntry} from an {@link Eml.Email} for {@link EmailViewer}.
 *
 * **Details**
 *
 * Converts HTML email bodies safely into a {@link Document.Document} via
 * `Convert.htmlToDocument` so they render without `innerHTML`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const emailFromEml = (email: Eml.Email, id?: string): EmailEntry => {
  const from = Eml.from(email)
  const to = Eml.to(email)
  const cc = Eml.header(email, "Cc")
  const dt = Eml.date(email)
  const dateStr = dt !== undefined ? DateTime.formatIso(dt) : Eml.header(email, "Date")
  const textBody = Eml.text(email)
  const htmlBody = Eml.html(email)
  const atts = email.pipe(
    Eml.attachments,
    Arr.map((a) => ({
      filename: a.filename,
      contentType: a.contentType,
      size: a.bytes.length
    }))
  )
  const signed = Eml.isSigned(email)
  const encrypted = Eml.isEncrypted(email)
  return {
    id: id ?? Eml.messageId(email) ?? "message-1",
    subject: Eml.subject(email) ?? "(No subject)",
    ...(from !== undefined ? { from } : {}),
    ...(to !== undefined ? { to } : {}),
    ...(cc !== undefined ? { cc } : {}),
    ...(dateStr !== undefined ? { date: dateStr } : {}),
    ...(textBody !== undefined ? { text: textBody } : {}),
    ...(htmlBody !== undefined ? { htmlDocument: Convert.htmlToDocument(htmlBody) } : {}),
    ...(atts.length > 0 ? { attachments: atts } : {}),
    ...(signed ? { isSigned: true } : {}),
    ...(encrypted ? { isEncrypted: true } : {})
  }
}

/**
 * Extracts {@link EmailEntry} items from an array of {@link Mbox.Entry} or
 * {@link Eml.Email} values for {@link EmailViewer}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const emailsFromMbox = (
  entries: ReadonlyArray<Mbox.Entry | Eml.Email>
): ReadonlyArray<EmailEntry> =>
  Arr.map(entries, (entry, i) => {
    const email = "email" in entry ? entry.email : entry
    return emailFromEml(email, Eml.messageId(email) ?? `message-${i + 1}`)
  })

/**
 * Messages handled by {@link EmailViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const EmailViewerMessage = UiSchema.TaggedEnum({
  SelectMessage: { index: Schema.Finite },
  SelectAttachment: { attachmentIndex: Schema.Finite, filename: Schema.String },
  ClickedLink: { url: Schema.String },
  ToggleReply: {},
  EditReplyDraft: { body: Schema.String },
  SendReply: {}
})

/**
 * Events emitted by {@link EmailViewer} to its parent component.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const EmailViewerEvents = UiSchema.TaggedEnum({
  SelectedMessage: { index: Schema.Finite, id: Schema.String },
  SelectedAttachment: { messageIndex: Schema.Finite, attachmentIndex: Schema.Finite, filename: Schema.String },
  ClickedLink: { url: Schema.String },
  SentReply: { messageIndex: Schema.Finite, id: Schema.String, body: Schema.String }
})

/**
 * Host-agnostic `effect/ui` viewer component for email messages and mailboxes
 * ({@link emailFromEml} or {@link emailsFromMbox}).
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const EmailViewer = Component.define({
  name: "EmailViewer",
  props: Schema.Struct({
    messages: Schema.Array(EmailEntrySchema),
    initialMessage: Schema.optional(Schema.Finite),
    showList: Schema.optional(Schema.Boolean),
    allowReply: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    index: Schema.Finite,
    composingReply: Schema.Boolean,
    replyDraft: Schema.String
  }),
  message: EmailViewerMessage,
  events: EmailViewerEvents
}).make({
  init: ($) => ({
    index: clampSlideIndex($.props.initialMessage ?? 0, $.props.messages.length),
    composingReply: false,
    replyDraft: ""
  }),
  update: ($, message) =>
    EmailViewerMessage.match(message, {
      SelectMessage: ({ index }) => {
        const next = clampSlideIndex(index, $.props.messages.length)
        const item = $.props.messages[next]
        if (item === undefined) return $.model
        return $.set({ index: next, composingReply: false, replyDraft: "" }).emit(
          EmailViewerEvents.SelectedMessage({ index: next, id: item.id })
        )
      },
      SelectAttachment: ({ attachmentIndex, filename }) =>
        $.emit(EmailViewerEvents.SelectedAttachment({
          messageIndex: clampSlideIndex($.model.index, $.props.messages.length),
          attachmentIndex,
          filename
        })),
      ClickedLink: ({ url }) => $.emit(EmailViewerEvents.ClickedLink({ url })),
      ToggleReply: () => ({ ...$.model, composingReply: !$.model.composingReply }),
      EditReplyDraft: ({ body }) => ({ ...$.model, replyDraft: body }),
      SendReply: () => {
        const idx = clampSlideIndex($.model.index, $.props.messages.length)
        const item = $.props.messages[idx]
        if (item === undefined) return $.model
        const body = $.model.replyDraft
        return $.set({ ...$.model, composingReply: false, replyDraft: "" }).emit(
          EmailViewerEvents.SentReply({ messageIndex: idx, id: item.id, body })
        )
      }
    }),
  view: (h, model) => {
    const messages = h.props.messages
    const index = clampSlideIndex(model.index, messages.length)
    const current = messages[index]
    const showList = (h.props.showList ?? messages.length > 1) && messages.length > 0
    return h.el("section").attr("data-office-email-viewer", "true").attr("aria-label", "Email viewer").children(
      showList
        ? h.el("nav").attr("aria-label", "Messages").attr("data-office-email-list", "true").children(
          Arr.map(messages, (msg, i) => {
            const active = i === index
            return h.el("button")
              .key(msg.id)
              .attr("type", "button")
              .attr("aria-current", active ? "true" : undefined)
              .attr("data-active", active ? "true" : undefined)
              .on("click", EmailViewerMessage.SelectMessage({ index: i }))
              .children(msg.subject)
          })
        )
        : undefined,
      current !== undefined
        ? h.el("article").attr("data-office-email-message", "true").children(
          h.el("header").attr("data-office-email-headers", "true").children(
            h.el("h2").attr("data-office-email-subject", "true").children(current.subject),
            current.from !== undefined
              ? h.el("p").attr("data-office-email-from", "true").children(`From: ${current.from}`)
              : undefined,
            current.to !== undefined
              ? h.el("p").attr("data-office-email-to", "true").children(`To: ${current.to}`)
              : undefined,
            current.cc !== undefined
              ? h.el("p").attr("data-office-email-cc", "true").children(`Cc: ${current.cc}`)
              : undefined,
            current.date !== undefined
              ? h.el("time").attr("data-office-email-date", "true").children(current.date)
              : undefined,
            current.isSigned === true
              ? h.el("span").attr("data-office-email-signed", "true").children("Signed")
              : undefined,
            current.isEncrypted === true
              ? h.el("span").attr("data-office-email-encrypted", "true").children("Encrypted")
              : undefined
          ),
          h.el("div").attr("data-office-email-body", "true").children(
            current.htmlDocument !== undefined
              ? viewDocument(h, current.htmlDocument, {
                onLinkClick: (url) => EmailViewerMessage.ClickedLink({ url })
              })
              : current.text !== undefined
              ? h.el("pre").attr("data-office-email-text", "true").children(current.text)
              : undefined
          ),
          current.attachments !== undefined && current.attachments.length > 0
            ? h.el("section").attr("data-office-email-attachments", "true").attr("aria-label", "Attachments").children(
              Arr.map(current.attachments, (att, aIdx) =>
                h.el("button")
                  .key(`att-${aIdx}`)
                  .attr("type", "button")
                  .attr("data-content-type", att.contentType)
                  .on("click", EmailViewerMessage.SelectAttachment({ attachmentIndex: aIdx, filename: att.filename }))
                  .children(`${att.filename} (${att.size} B)`))
            )
            : undefined,
          h.props.allowReply === true
            ? h.el("section").attr("data-office-email-reply", "true").children(
              h.el("button")
                .attr("type", "button")
                .on("click", EmailViewerMessage.ToggleReply())
                .children(model.composingReply ? "Cancel reply" : "Reply"),
              model.composingReply
                ? h.el("div").attr("data-office-email-reply-composer", "true").children(
                  h.el("textarea")
                    .attr("aria-label", "Reply body")
                    .attr("data-office-email-reply-input", "true")
                    .attr("value", model.replyDraft)
                    .on(
                      "input",
                      (e: unknown) =>
                        typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                          ? EmailViewerMessage.EditReplyDraft({ body: e.value })
                          : undefined
                    ),
                  h.el("button")
                    .attr("type", "button")
                    .on("click", EmailViewerMessage.SendReply())
                    .children("Send reply")
                )
                : undefined
            )
            : undefined
        )
        : h.el("p").attr("data-office-email-empty", "true").children("No messages")
    )
  }
})

// ---------------------------------------------------------------------------
// CalendarViewer
// ---------------------------------------------------------------------------

/**
 * Schema for one calendar event passed to {@link CalendarViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const CalendarEventSchema = Schema.Struct({
  id: Schema.String,
  summary: Schema.String,
  start: Schema.optional(Schema.String),
  end: Schema.optional(Schema.String),
  location: Schema.optional(Schema.String),
  description: Schema.optional(Schema.String),
  status: Schema.optional(Schema.String),
  rrule: Schema.optional(Schema.String),
  organizer: Schema.optional(Schema.String),
  attendees: Schema.String.pipe(Schema.Array, Schema.optional)
})

/**
 * One calendar event entry consumed by {@link CalendarViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type CalendarEvent = typeof CalendarEventSchema.Type

/**
 * Schema for one calendar task (`VTODO`) passed to {@link CalendarViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const CalendarTodoSchema = Schema.Struct({
  id: Schema.String,
  summary: Schema.String,
  due: Schema.optional(Schema.String),
  status: Schema.optional(Schema.String),
  priority: Schema.optional(Schema.Finite),
  percentComplete: Schema.optional(Schema.Finite),
  description: Schema.optional(Schema.String)
})

/**
 * One calendar task entry consumed by {@link CalendarViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type CalendarTodo = typeof CalendarTodoSchema.Type

/**
 * Extracts events and tasks from an iCalendar ({@link Ical.Calendar}) for
 * {@link CalendarViewer}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const calendarFromIcal = (
  calendar: Ical.Calendar
): {
  readonly events: ReadonlyArray<CalendarEvent>
  readonly todos: ReadonlyArray<CalendarTodo>
} => ({
  events: calendar.pipe(
    Ical.events,
    Arr.map((ev, i) => {
      const org = Ical.organizer(ev)
      const atts = Arr.map(Ical.attendees(ev), (a) => (a.name !== undefined ? `${a.name} <${a.email}>` : a.email))
      return {
        id: ev.uid ?? `event-${i + 1}`,
        summary: ev.summary ?? "(Untitled event)",
        ...(ev.start !== undefined ? { start: DateTime.formatIso(ev.start) } : {}),
        ...(ev.end !== undefined ? { end: DateTime.formatIso(ev.end) } : {}),
        ...(ev.location !== undefined ? { location: ev.location } : {}),
        ...(ev.description !== undefined ? { description: ev.description } : {}),
        ...(ev.status !== undefined ? { status: ev.status } : {}),
        ...(ev.rrule !== undefined ? { rrule: ev.rrule } : {}),
        ...(org !== undefined ? { organizer: org.name !== undefined ? `${org.name} <${org.email}>` : org.email } : {}),
        ...(atts.length > 0 ? { attendees: atts } : {})
      }
    })
  ),
  todos: calendar.pipe(
    Ical.todos,
    Arr.map((td, i) => ({
      id: td.uid ?? `todo-${i + 1}`,
      summary: td.summary ?? "(Untitled task)",
      ...(td.due !== undefined ? { due: DateTime.formatIso(td.due) } : {}),
      ...(td.status !== undefined ? { status: td.status } : {}),
      ...(td.priority !== undefined ? { priority: td.priority } : {}),
      ...(td.percentComplete !== undefined ? { percentComplete: td.percentComplete } : {}),
      ...(td.description !== undefined ? { description: td.description } : {})
    }))
  )
})

/**
 * Messages handled by {@link CalendarViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const CalendarViewerMessage = UiSchema.TaggedEnum({
  SelectEvent: { index: Schema.Finite },
  SetQuery: { query: Schema.String },
  ToggleTodo: { index: Schema.Finite }
})

/**
 * Events emitted by {@link CalendarViewer} to its parent component.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const CalendarViewerEvents = UiSchema.TaggedEnum({
  SelectedEvent: { index: Schema.Finite, id: Schema.String, summary: Schema.String },
  ToggledTodo: { index: Schema.Finite, id: Schema.String, completed: Schema.Boolean }
})

/**
 * Host-agnostic `effect/ui` viewer component for iCalendar schedules and tasks
 * ({@link calendarFromIcal}).
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const CalendarViewer = Component.define({
  name: "CalendarViewer",
  props: Schema.Struct({
    events: Schema.Array(CalendarEventSchema),
    todos: CalendarTodoSchema.pipe(Schema.Array, Schema.optional),
    initialEvent: Schema.optional(Schema.Finite),
    editable: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    selectedEventIndex: Schema.NullOr(Schema.Finite),
    query: Schema.String
  }),
  message: CalendarViewerMessage,
  events: CalendarViewerEvents
}).make({
  init: ($) => ({
    selectedEventIndex: $.props.events.length > 0
      ? clampSlideIndex($.props.initialEvent ?? 0, $.props.events.length)
      : null,
    query: ""
  }),
  update: ($, message) =>
    CalendarViewerMessage.match(message, {
      SelectEvent: ({ index }) => {
        const ev = $.props.events[index]
        if (ev === undefined) return $.model
        return $.set({ ...$.model, selectedEventIndex: index }).emit(
          CalendarViewerEvents.SelectedEvent({ index, id: ev.id, summary: ev.summary })
        )
      },
      SetQuery: ({ query }) => ({ ...$.model, query }),
      ToggleTodo: ({ index }) => {
        const td = $.props.todos?.[index]
        if (td === undefined) return $.model
        const completed = td.status !== "COMPLETED"
        return $.emit(CalendarViewerEvents.ToggledTodo({ index, id: td.id, completed }))
      }
    }),
  view: (h, model) => {
    const q = Str.toLowerCase(Str.trim(model.query))
    const filtered = Arr.filter(
      Arr.map(h.props.events, (event, index) => ({ event, index })),
      ({ event }) =>
        q.length === 0 ||
        Str.includes(q)(Str.toLowerCase(event.summary)) ||
        (event.location !== undefined && Str.includes(q)(Str.toLowerCase(event.location))) ||
        (event.description !== undefined && Str.includes(q)(Str.toLowerCase(event.description)))
    )
    const selected = model.selectedEventIndex !== null ? h.props.events[model.selectedEventIndex] : undefined
    const todos = h.props.todos ?? []
    return h.el("section").attr("data-office-calendar-viewer", "true").attr("aria-label", "Calendar viewer").children(
      h.el("input")
        .attr("type", "search")
        .attr("aria-label", "Filter events")
        .attr("data-office-calendar-search", "true")
        .attr("value", model.query)
        .on(
          "input",
          (e: unknown) =>
            typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
              ? CalendarViewerMessage.SetQuery({ query: e.value })
              : undefined
        ),
      filtered.length > 0
        ? h.el("ul").attr("data-office-calendar-events", "true").children(
          Arr.map(filtered, ({ event, index }) => {
            const active = model.selectedEventIndex === index
            return h.el("li").key(event.id).children(
              h.el("button")
                .attr("type", "button")
                .attr("aria-current", active ? "true" : undefined)
                .attr("data-active", active ? "true" : undefined)
                .on("click", CalendarViewerMessage.SelectEvent({ index }))
                .children(event.summary)
            )
          })
        )
        : h.el("p").attr("data-office-calendar-empty", "true").children("No events"),
      selected !== undefined
        ? h.el("aside").attr("data-office-calendar-detail", "true").attr("aria-label", "Event details").children(
          h.el("h2").children(selected.summary),
          selected.start !== undefined
            ? h.el("p").attr("data-office-event-time", "true").children(
              selected.end !== undefined ? `${selected.start} – ${selected.end}` : selected.start
            )
            : undefined,
          selected.location !== undefined
            ? h.el("p").attr("data-office-event-location", "true").children(selected.location)
            : undefined,
          selected.status !== undefined
            ? h.el("p").attr("data-office-event-status", "true").children(selected.status)
            : undefined,
          selected.rrule !== undefined
            ? h.el("p").attr("data-office-event-rrule", "true").children(selected.rrule)
            : undefined,
          selected.organizer !== undefined
            ? h.el("p").attr("data-office-event-organizer", "true").children(selected.organizer)
            : undefined,
          selected.attendees !== undefined && selected.attendees.length > 0
            ? h.el("ul").attr("data-office-event-attendees", "true").children(
              Arr.map(selected.attendees, (a, i) => h.el("li").key(`att-${i}`).children(a))
            )
            : undefined,
          selected.description !== undefined
            ? h.el("p").attr("data-office-event-description", "true").children(selected.description)
            : undefined
        )
        : undefined,
      todos.length > 0
        ? h.el("section").attr("data-office-calendar-todos", "true").attr("aria-label", "Tasks").children(
          h.el("ul").children(
            Arr.map(todos, (td, tdIdx) => {
              const completed = td.status === "COMPLETED"
              return h.el("li")
                .key(td.id)
                .attr("data-status", td.status)
                .children(
                  h.props.editable === true
                    ? h.el("button")
                      .attr("type", "button")
                      .attr("aria-pressed", completed ? "true" : "false")
                      .attr("data-office-todo-toggle", td.id)
                      .on("click", CalendarViewerMessage.ToggleTodo({ index: tdIdx }))
                      .children(td.summary)
                    : td.summary
                )
            })
          )
        )
        : undefined
    )
  }
})

// ---------------------------------------------------------------------------
// ContactViewer
// ---------------------------------------------------------------------------

/**
 * Schema for a typed contact field (email or phone) in {@link ContactEntry}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const ContactFieldSchema = Schema.Struct({
  value: Schema.String,
  type: Schema.optional(Schema.String)
})

/**
 * A typed email or phone field rendered by {@link ContactViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type ContactField = typeof ContactFieldSchema.Type

/**
 * Schema for one contact card passed to {@link ContactViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const ContactEntrySchema = Schema.Struct({
  id: Schema.String,
  fullName: Schema.String,
  organization: Schema.optional(Schema.String),
  title: Schema.optional(Schema.String),
  emails: ContactFieldSchema.pipe(Schema.Array, Schema.optional),
  phones: ContactFieldSchema.pipe(Schema.Array, Schema.optional),
  addresses: Schema.String.pipe(Schema.Array, Schema.optional),
  url: Schema.optional(Schema.String),
  birthday: Schema.optional(Schema.String),
  note: Schema.optional(Schema.String),
  categories: Schema.String.pipe(Schema.Array, Schema.optional)
})

/**
 * One contact card entry consumed by {@link ContactViewer}.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export type ContactEntry = typeof ContactEntrySchema.Type

const formatVcardAddress = (addr: Vcard.Address): string =>
  Arr.join(
    Arr.filter(
      [addr.street, addr.extended, addr.city, addr.region, addr.postalCode, addr.country],
      (part): part is string => part !== undefined && part.length > 0
    ),
    ", "
  )

/**
 * Extracts {@link ContactEntry} cards from a vCard ({@link Vcard.AddressBook})
 * for {@link ContactViewer}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.14.0
 */
export const contactsFromVcard = (book: Vcard.AddressBook): ReadonlyArray<ContactEntry> =>
  book.pipe(
    Vcard.contacts,
    Arr.map((c, i) => {
      const emails = Arr.map(c.emails, (e) => ({
        value: e.value,
        ...(e.type !== undefined ? { type: e.type } : {})
      }))
      const phones = Arr.map(c.phones, (p) => ({
        value: p.value,
        ...(p.type !== undefined ? { type: p.type } : {})
      }))
      const addresses = Arr.filter(Arr.map(c.addresses, formatVcardAddress), (s) => s.length > 0)
      return {
        id: c.uid ?? `contact-${i + 1}`,
        fullName: c.fullName ?? "(Unnamed contact)",
        ...(c.organization !== undefined ? { organization: c.organization } : {}),
        ...(c.title !== undefined ? { title: c.title } : {}),
        ...(emails.length > 0 ? { emails } : {}),
        ...(phones.length > 0 ? { phones } : {}),
        ...(addresses.length > 0 ? { addresses } : {}),
        ...(c.url !== undefined ? { url: c.url } : {}),
        ...(c.birthday !== undefined ? { birthday: c.birthday } : {}),
        ...(c.note !== undefined ? { note: c.note } : {}),
        ...(c.categories.length > 0 ? { categories: c.categories } : {})
      }
    })
  )

/**
 * Messages handled by {@link ContactViewer}.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const ContactViewerMessage = UiSchema.TaggedEnum({
  SelectContact: { index: Schema.Finite },
  SetQuery: { query: Schema.String },
  ClickedLink: { url: Schema.String },
  StartEdit: {},
  CancelEdit: {},
  EditField: { field: Schema.Literals(["fullName", "title", "organization", "note"]), value: Schema.String },
  SaveEdit: {}
})

/**
 * Events emitted by {@link ContactViewer} to its parent component.
 *
 * @stability experimental
 * @category schemas
 * @since 0.14.0
 */
export const ContactViewerEvents = UiSchema.TaggedEnum({
  SelectedContact: { index: Schema.Finite, id: Schema.String, fullName: Schema.String },
  ClickedLink: { url: Schema.String },
  EditedContact: {
    index: Schema.Finite,
    id: Schema.String,
    fullName: Schema.String,
    title: Schema.String,
    organization: Schema.String,
    note: Schema.String
  }
})

/**
 * Host-agnostic `effect/ui` viewer component for vCard address books
 * ({@link contactsFromVcard}).
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const ContactViewer = Component.define({
  name: "ContactViewer",
  props: Schema.Struct({
    contacts: Schema.Array(ContactEntrySchema),
    initialContact: Schema.optional(Schema.Finite),
    editable: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    selectedIndex: Schema.Finite,
    query: Schema.String,
    editing: Schema.Boolean,
    draftName: Schema.String,
    draftTitle: Schema.String,
    draftOrg: Schema.String,
    draftNote: Schema.String
  }),
  message: ContactViewerMessage,
  events: ContactViewerEvents
}).make({
  init: ($) => ({
    selectedIndex: clampSlideIndex($.props.initialContact ?? 0, $.props.contacts.length),
    query: "",
    editing: false,
    draftName: "",
    draftTitle: "",
    draftOrg: "",
    draftNote: ""
  }),
  update: ($, message) =>
    ContactViewerMessage.match(message, {
      SelectContact: ({ index }) => {
        const contact = $.props.contacts[index]
        if (contact === undefined) return $.model
        return $.set({ ...$.model, selectedIndex: index, editing: false }).emit(
          ContactViewerEvents.SelectedContact({ index, id: contact.id, fullName: contact.fullName })
        )
      },
      SetQuery: ({ query }) => ({ ...$.model, query }),
      ClickedLink: ({ url }) => $.emit(ContactViewerEvents.ClickedLink({ url })),
      StartEdit: () => {
        const c = $.props.contacts[clampSlideIndex($.model.selectedIndex, $.props.contacts.length)]
        if (c === undefined) return $.model
        return {
          ...$.model,
          editing: true,
          draftName: c.fullName,
          draftTitle: c.title ?? "",
          draftOrg: c.organization ?? "",
          draftNote: c.note ?? ""
        }
      },
      CancelEdit: () => ({ ...$.model, editing: false }),
      EditField: ({ field, value }) => {
        if (field === "fullName") return { ...$.model, draftName: value }
        if (field === "title") return { ...$.model, draftTitle: value }
        if (field === "organization") return { ...$.model, draftOrg: value }
        return { ...$.model, draftNote: value }
      },
      SaveEdit: () => {
        const index = clampSlideIndex($.model.selectedIndex, $.props.contacts.length)
        const c = $.props.contacts[index]
        if (c === undefined) return $.model
        return $.set({ ...$.model, editing: false }).emit(
          ContactViewerEvents.EditedContact({
            index,
            id: c.id,
            fullName: $.model.draftName,
            title: $.model.draftTitle,
            organization: $.model.draftOrg,
            note: $.model.draftNote
          })
        )
      }
    }),
  view: (h, model) => {
    const q = Str.toLowerCase(Str.trim(model.query))
    const filtered = Arr.filter(
      Arr.map(h.props.contacts, (contact, index) => ({ contact, index })),
      ({ contact }) =>
        q.length === 0 ||
        Str.includes(q)(Str.toLowerCase(contact.fullName)) ||
        (contact.organization !== undefined && Str.includes(q)(Str.toLowerCase(contact.organization))) ||
        (contact.title !== undefined && Str.includes(q)(Str.toLowerCase(contact.title))) ||
        Arr.some(contact.emails ?? [], (e) => Str.includes(q)(Str.toLowerCase(e.value)))
    )
    const selected = h.props.contacts[clampSlideIndex(model.selectedIndex, h.props.contacts.length)]
    return h.el("section").attr("data-office-contact-viewer", "true").attr("aria-label", "Contact viewer").children(
      h.el("input")
        .attr("type", "search")
        .attr("aria-label", "Filter contacts")
        .attr("data-office-contact-search", "true")
        .attr("value", model.query)
        .on(
          "input",
          (e: unknown) =>
            typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
              ? ContactViewerMessage.SetQuery({ query: e.value })
              : undefined
        ),
      filtered.length > 0
        ? h.el("nav").attr("aria-label", "Contacts").attr("data-office-contact-list", "true").children(
          Arr.map(filtered, ({ contact, index }) => {
            const active = index === model.selectedIndex
            return h.el("button")
              .key(contact.id)
              .attr("type", "button")
              .attr("aria-current", active ? "true" : undefined)
              .attr("data-active", active ? "true" : undefined)
              .on("click", ContactViewerMessage.SelectContact({ index }))
              .children(contact.fullName)
          })
        )
        : h.el("p").attr("data-office-contact-empty", "true").children("No contacts"),
      selected !== undefined
        ? h.el("article").attr("data-office-contact-card", "true").children(
          h.el("h2").attr("data-office-contact-name", "true").children(selected.fullName),
          selected.title !== undefined
            ? h.el("p").attr("data-office-contact-title", "true").children(selected.title)
            : undefined,
          selected.organization !== undefined
            ? h.el("p").attr("data-office-contact-org", "true").children(selected.organization)
            : undefined,
          selected.emails !== undefined && selected.emails.length > 0
            ? h.el("ul").attr("data-office-contact-emails", "true").children(
              Arr.map(selected.emails, (e, i) =>
                h.el("li").key(`email-${i}`).attr("data-field-type", e.type).children(
                  h.el("a")
                    .attr("href", `mailto:${e.value}`)
                    .on("click", ContactViewerMessage.ClickedLink({ url: `mailto:${e.value}` }), {
                      preventDefault: true
                    })
                    .children(e.value)
                ))
            )
            : undefined,
          selected.phones !== undefined && selected.phones.length > 0
            ? h.el("ul").attr("data-office-contact-phones", "true").children(
              Arr.map(selected.phones, (p, i) =>
                h.el("li").key(`phone-${i}`).attr("data-field-type", p.type).children(
                  h.el("a")
                    .attr("href", `tel:${p.value}`)
                    .on("click", ContactViewerMessage.ClickedLink({ url: `tel:${p.value}` }), { preventDefault: true })
                    .children(p.value)
                ))
            )
            : undefined,
          selected.addresses !== undefined && selected.addresses.length > 0
            ? h.el("ul").attr("data-office-contact-addresses", "true").children(
              Arr.map(selected.addresses, (a, i) => h.el("li").key(`addr-${i}`).children(a))
            )
            : undefined,
          selected.url !== undefined && isSafeUrl(selected.url)
            ? h.el("a")
              .attr("data-office-contact-url", "true")
              .attr("href", selected.url)
              .on("click", ContactViewerMessage.ClickedLink({ url: selected.url }), { preventDefault: true })
              .children(selected.url)
            : undefined,
          selected.birthday !== undefined
            ? h.el("p").attr("data-office-contact-birthday", "true").children(selected.birthday)
            : undefined,
          selected.note !== undefined
            ? h.el("p").attr("data-office-contact-note", "true").children(selected.note)
            : undefined,
          h.props.editable === true && !model.editing
            ? h.el("button")
              .attr("type", "button")
              .on("click", ContactViewerMessage.StartEdit())
              .children("Edit contact")
            : undefined,
          h.props.editable === true && model.editing
            ? h.el("div").attr("data-office-contact-editor", "true").children(
              h.el("input")
                .attr("type", "text")
                .attr("aria-label", "Full name")
                .attr("data-office-contact-edit-name", "true")
                .attr("value", model.draftName)
                .on(
                  "input",
                  (e: unknown) =>
                    typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                      ? ContactViewerMessage.EditField({ field: "fullName", value: e.value })
                      : undefined
                ),
              h.el("input")
                .attr("type", "text")
                .attr("aria-label", "Title")
                .attr("data-office-contact-edit-title", "true")
                .attr("value", model.draftTitle)
                .on(
                  "input",
                  (e: unknown) =>
                    typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                      ? ContactViewerMessage.EditField({ field: "title", value: e.value })
                      : undefined
                ),
              h.el("input")
                .attr("type", "text")
                .attr("aria-label", "Organization")
                .attr("data-office-contact-edit-org", "true")
                .attr("value", model.draftOrg)
                .on(
                  "input",
                  (e: unknown) =>
                    typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                      ? ContactViewerMessage.EditField({ field: "organization", value: e.value })
                      : undefined
                ),
              h.el("textarea")
                .attr("aria-label", "Note")
                .attr("data-office-contact-edit-note", "true")
                .attr("value", model.draftNote)
                .on(
                  "input",
                  (e: unknown) =>
                    typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                      ? ContactViewerMessage.EditField({ field: "note", value: e.value })
                      : undefined
                ),
              h.el("button")
                .attr("type", "button")
                .on("click", ContactViewerMessage.SaveEdit())
                .children("Save contact"),
              h.el("button")
                .attr("type", "button")
                .on("click", ContactViewerMessage.CancelEdit())
                .children("Cancel")
            )
            : undefined
        )
        : undefined
    )
  }
})

// ---------------------------------------------------------------------------
// Headless parts components (zero DOM / layout / copy lock-in)
// ---------------------------------------------------------------------------

/**
 * Headless `effect/ui` parts component for a {@link Document.Document}.
 *
 * **Details**
 *
 * Supplies state (`outline`, `activeHeadingId`) and element decorators
 * (`root`, `outline`, `outlineItem`, `link`) so consumers control all markup,
 * layout, and copy. Pair with {@link viewDocument} to render the document body.
 *
 * @see {@link ProseViewer} for a ready-made default view
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const Prose = Component.define({
  name: "Prose",
  props: Schema.Struct({
    document: DocumentSchema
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
  parts: (p, model) => {
    const outline: Array<{ readonly id: string; readonly text: string; readonly level: Document.HeadingLevel }> = []
    collectOutline(p.props.document.blocks, { value: 0 }, outline)
    return {
      outline,
      activeHeadingId: model.activeHeadingId,
      root: p.part((el) => el.attr("data-office-prose-viewer", "true")),
      outlineNav: p.part((el) => el.attr("aria-label", "Table of contents").attr("data-office-outline", "true")),
      outlineItem: p.part((
        el,
        entry: { readonly id: string; readonly text: string; readonly level: Document.HeadingLevel }
      ) => {
        const active = model.activeHeadingId === entry.id
        return el
          .attr("type", "button")
          .attr("data-level", String(entry.level))
          .attr("aria-current", active ? "location" : undefined)
          .attr("data-active", active ? "true" : undefined)
          .on("click", ProseViewerMessage.ClickedHeading(entry))
      }),
      link: p.part((el, url: string) =>
        isSafeUrl(url)
          ? el.attr("href", url).on("click", ProseViewerMessage.ClickedLink({ url }), { preventDefault: true })
          : el.attr("data-office-unsafe-link", "true")
      )
    }
  }
})

/**
 * Headless `effect/ui` parts component for a slide deck ({@link slidesFromPptx}
 * or {@link slidesFromOdp}).
 *
 * **Details**
 *
 * Supplies slide state (`index`, `count`, `current`, `hasPrev`, `hasNext`,
 * `showNotes`, `hasNotes`, `notesDraft`) and element decorators (`root`,
 * `toolbar`, `prev`, `next`, `toggleNotes`, `stage`, `thumbnail`, `notes`,
 * `notesInput`, `saveNotes`) with keyboard navigation and ARIA attributes,
 * leaving all markup, layout, and copy to the consumer.
 *
 * @see {@link SlideViewer} for a ready-made default view
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const SlideDeck = Component.define({
  name: "SlideDeck",
  props: Schema.Struct({
    slides: Schema.Array(SlideEntrySchema),
    initialSlide: Schema.optional(Schema.Finite),
    showNotes: Schema.optional(Schema.Boolean)
  }),
  model: Schema.Struct({
    index: Schema.Finite,
    showNotes: Schema.Boolean,
    notesDraft: Schema.NullOr(Schema.String)
  }),
  message: SlideViewerMessage,
  events: SlideViewerEvents
}).make({
  init: ($) => ({
    index: clampSlideIndex($.props.initialSlide ?? 0, $.props.slides.length),
    showNotes: $.props.showNotes ?? false,
    notesDraft: null
  }),
  update: ($, message) => {
    const count = $.props.slides.length
    const moveTo = (target: number) => {
      const next = clampSlideIndex(target, count)
      if (next === $.model.index) return $.model
      return $.set({ ...$.model, index: next, notesDraft: null }).emit(SlideViewerEvents.ChangedSlide({ index: next }))
    }
    return SlideViewerMessage.match(message, {
      GoTo: ({ index }) => moveTo(index),
      Prev: () => moveTo($.model.index - 1),
      Next: () => moveTo($.model.index + 1),
      First: () => moveTo(0),
      Last: () => moveTo(count - 1),
      ToggleNotes: () => ({ ...$.model, showNotes: !$.model.showNotes }),
      EditNotesDraft: ({ notes }) => ({ ...$.model, notesDraft: notes }),
      SaveNotes: () => {
        const index = clampSlideIndex($.model.index, count)
        const current = $.props.slides[index]
        if (current === undefined) return $.model
        const notes = $.model.notesDraft ?? current.notes ?? ""
        return $.set({ ...$.model, notesDraft: null }).emit(SlideViewerEvents.EditedNotes({ index, notes }))
      },
      KeyDown: ({ key }) => {
        if (key === "ArrowRight" || key === "ArrowDown" || key === "PageDown") return moveTo($.model.index + 1)
        if (key === "ArrowLeft" || key === "ArrowUp" || key === "PageUp") return moveTo($.model.index - 1)
        if (key === "Home") return moveTo(0)
        if (key === "End") return moveTo(count - 1)
        return $.model
      }
    })
  },
  parts: (p, model) => {
    const slides = p.props.slides
    const count = slides.length
    const index = clampSlideIndex(model.index, count)
    const current = slides[index]
    const hasNotes = current?.notes !== undefined && current.notes.length > 0
    const notesDraft = model.notesDraft ?? current?.notes ?? ""
    return {
      index,
      count,
      current,
      hasPrev: index > 0,
      hasNext: index < count - 1,
      showNotes: model.showNotes,
      hasNotes,
      notesDraft,
      root: p.part((el) =>
        el
          .attr("data-office-slide-viewer", "true")
          .attr("tabindex", "0")
          .on(
            "keydown",
            (e: unknown) =>
              typeof e === "object" && e !== null && "key" in e && typeof e.key === "string"
                ? SlideViewerMessage.KeyDown({ key: e.key })
                : undefined
          )
      ),
      toolbar: p.part((el) => el.attr("role", "toolbar").attr("data-office-slide-toolbar", "true")),
      prev: p.part((el) =>
        el
          .attr("type", "button")
          .attr("disabled", index <= 0 ? "true" : undefined)
          .on("click", SlideViewerMessage.Prev())
      ),
      next: p.part((el) =>
        el
          .attr("type", "button")
          .attr("disabled", index >= count - 1 ? "true" : undefined)
          .on("click", SlideViewerMessage.Next())
      ),
      toggleNotes: p.part((el) =>
        el
          .attr("type", "button")
          .attr("aria-pressed", model.showNotes ? "true" : "false")
          .on("click", SlideViewerMessage.ToggleNotes())
      ),
      stage: p.part((el) => el.attr("data-office-slide-stage", "true").attr("data-slide-index", String(index))),
      thumbnail: p.part((el, i: number) => {
        const active = i === index
        return el
          .attr("type", "button")
          .attr("aria-current", active ? "true" : undefined)
          .attr("data-active", active ? "true" : undefined)
          .on("click", SlideViewerMessage.GoTo({ index: i }))
      }),
      notes: p.part((el) => el.attr("data-office-slide-notes", "true")),
      notesInput: p.part((el) =>
        el
          .attr("data-office-slide-notes-editor", "true")
          .attr("value", notesDraft)
          .on(
            "input",
            (e: unknown) =>
              typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                ? SlideViewerMessage.EditNotesDraft({ notes: e.value })
                : undefined
          )
      ),
      saveNotes: p.part((el) => el.attr("type", "button").on("click", SlideViewerMessage.SaveNotes()))
    }
  }
})

/**
 * Headless `effect/ui` parts component for a spreadsheet workbook
 * ({@link sheetsFromXlsx} or {@link sheetsFromOds}).
 *
 * **Details**
 *
 * Supplies sheet and cell selection state (`sheetIndex`, `sheet`, `activeRow`,
 * `activeCol`, `activeAddress`, `activeCell`, `cellDraft`) and element
 * decorators (`root`, `tabList`, `tab`, `grid`, `cell`, `cellInput`,
 * `commitCell`) with zero DOM or layout lock-in.
 *
 * @see {@link WorkbookViewer} for a ready-made default view
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const Workbook = Component.define({
  name: "Workbook",
  props: Schema.Struct({
    sheets: Schema.Array(WorkbookSheetSchema),
    initialSheet: Schema.optional(Schema.Finite)
  }),
  model: Schema.Struct({
    sheetIndex: Schema.Finite,
    activeRow: Schema.NullOr(Schema.Finite),
    activeCol: Schema.NullOr(Schema.Finite),
    cellDraft: Schema.NullOr(Schema.String)
  }),
  message: WorkbookViewerMessage,
  events: WorkbookViewerEvents
}).make({
  init: ($) => ({
    sheetIndex: clampSlideIndex($.props.initialSheet ?? 0, $.props.sheets.length),
    activeRow: null,
    activeCol: null,
    cellDraft: null
  }),
  update: ($, message) =>
    WorkbookViewerMessage.match(message, {
      SelectSheet: ({ index }) => {
        const next = clampSlideIndex(index, $.props.sheets.length)
        const sheet = $.props.sheets[next]
        if (sheet === undefined) return $.model
        return $.set({ sheetIndex: next, activeRow: null, activeCol: null, cellDraft: null }).emit(
          WorkbookViewerEvents.SelectedSheet({ index: next, name: sheet.name })
        )
      },
      SelectCell: ({ col, row }) => {
        const sheet = $.props.sheets[clampSlideIndex($.model.sheetIndex, $.props.sheets.length)]
        if (sheet === undefined) return $.model
        const cell = sheet.rows[row]?.[col] ?? { display: "", type: "empty" as const }
        const address = formatAddress(col + 1, row + 1)
        const initialDraft = cell.formula !== undefined ? `=${cell.formula}` : cell.display
        return $.set({ ...$.model, activeRow: row, activeCol: col, cellDraft: initialDraft }).emit(
          WorkbookViewerEvents.SelectedCell({
            sheet: sheet.name,
            address,
            row,
            col,
            display: cell.display,
            ...(cell.formula !== undefined ? { formula: cell.formula } : {})
          })
        )
      },
      EditCellDraft: ({ value }) => ({ ...$.model, cellDraft: value }),
      CommitCell: () => {
        const sheet = $.props.sheets[clampSlideIndex($.model.sheetIndex, $.props.sheets.length)]
        if (sheet === undefined || $.model.activeRow === null || $.model.activeCol === null) return $.model
        const row = $.model.activeRow
        const col = $.model.activeCol
        const address = formatAddress(col + 1, row + 1)
        const value = $.model.cellDraft ?? ""
        return $.emit(WorkbookViewerEvents.EditedCell({ sheet: sheet.name, address, row, col, value }))
      }
    }),
  parts: (p, model) => {
    const sheets = p.props.sheets
    const sheetIndex = clampSlideIndex(model.sheetIndex, sheets.length)
    const sheet = sheets[sheetIndex]
    const activeCell = sheet !== undefined && model.activeRow !== null && model.activeCol !== null
      ? sheet.rows[model.activeRow]?.[model.activeCol]
      : undefined
    const activeAddress = model.activeRow !== null && model.activeCol !== null
      ? formatAddress(model.activeCol + 1, model.activeRow + 1)
      : undefined
    const activeFormulaText = activeCell?.formula !== undefined ? `=${activeCell.formula}` : (activeCell?.display ?? "")
    const cellDraft = model.cellDraft ?? activeFormulaText
    return {
      sheetIndex,
      sheet,
      activeRow: model.activeRow,
      activeCol: model.activeCol,
      activeAddress,
      activeCell,
      cellDraft,
      root: p.part((el) => el.attr("data-office-workbook-viewer", "true")),
      tabList: p.part((el) => el.attr("role", "tablist").attr("data-office-sheet-tabs", "true")),
      tab: p.part((el, i: number) => {
        const active = i === sheetIndex
        return el
          .attr("type", "button")
          .attr("role", "tab")
          .attr("aria-selected", active ? "true" : "false")
          .attr("data-active", active ? "true" : undefined)
          .on("click", WorkbookViewerMessage.SelectSheet({ index: i }))
      }),
      grid: p.part((el) => el.attr("role", "grid").attr("data-office-workbook-grid", "true")),
      cell: p.part((el, row: number, col: number) => {
        const active = model.activeRow === row && model.activeCol === col
        const c = sheet?.rows[row]?.[col]
        return el
          .attr("data-cell-type", c?.type)
          .attr("aria-selected", active ? "true" : undefined)
          .attr("data-active", active ? "true" : undefined)
          .on("click", WorkbookViewerMessage.SelectCell({ row, col }))
      }),
      cellInput: p.part((el) =>
        el
          .attr("data-office-cell-editor", "true")
          .attr("value", cellDraft)
          .on(
            "input",
            (e: unknown) =>
              typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                ? WorkbookViewerMessage.EditCellDraft({ value: e.value })
                : undefined
          )
      ),
      commitCell: p.part((el) => el.attr("type", "button").on("click", WorkbookViewerMessage.CommitCell()))
    }
  }
})

/**
 * Headless `effect/ui` parts component for email messages and mailboxes
 * ({@link emailFromEml} or {@link emailsFromMbox}).
 *
 * @see {@link EmailViewer} for a ready-made default view
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const Mailbox = Component.define({
  name: "Mailbox",
  props: Schema.Struct({
    messages: Schema.Array(EmailEntrySchema),
    initialMessage: Schema.optional(Schema.Finite)
  }),
  model: Schema.Struct({
    index: Schema.Finite,
    composingReply: Schema.Boolean,
    replyDraft: Schema.String
  }),
  message: EmailViewerMessage,
  events: EmailViewerEvents
}).make({
  init: ($) => ({
    index: clampSlideIndex($.props.initialMessage ?? 0, $.props.messages.length),
    composingReply: false,
    replyDraft: ""
  }),
  update: ($, message) =>
    EmailViewerMessage.match(message, {
      SelectMessage: ({ index }) => {
        const next = clampSlideIndex(index, $.props.messages.length)
        const item = $.props.messages[next]
        if (item === undefined) return $.model
        return $.set({ index: next, composingReply: false, replyDraft: "" }).emit(
          EmailViewerEvents.SelectedMessage({ index: next, id: item.id })
        )
      },
      SelectAttachment: ({ attachmentIndex, filename }) =>
        $.emit(EmailViewerEvents.SelectedAttachment({
          messageIndex: clampSlideIndex($.model.index, $.props.messages.length),
          attachmentIndex,
          filename
        })),
      ClickedLink: ({ url }) => $.emit(EmailViewerEvents.ClickedLink({ url })),
      ToggleReply: () => ({ ...$.model, composingReply: !$.model.composingReply }),
      EditReplyDraft: ({ body }) => ({ ...$.model, replyDraft: body }),
      SendReply: () => {
        const idx = clampSlideIndex($.model.index, $.props.messages.length)
        const item = $.props.messages[idx]
        if (item === undefined) return $.model
        const body = $.model.replyDraft
        return $.set({ ...$.model, composingReply: false, replyDraft: "" }).emit(
          EmailViewerEvents.SentReply({ messageIndex: idx, id: item.id, body })
        )
      }
    }),
  parts: (p, model) => {
    const messages = p.props.messages
    const index = clampSlideIndex(model.index, messages.length)
    const current = messages[index]
    return {
      index,
      current,
      composingReply: model.composingReply,
      replyDraft: model.replyDraft,
      root: p.part((el) => el.attr("data-office-email-viewer", "true")),
      messageItem: p.part((el, i: number) => {
        const active = i === index
        return el
          .attr("type", "button")
          .attr("aria-current", active ? "true" : undefined)
          .attr("data-active", active ? "true" : undefined)
          .on("click", EmailViewerMessage.SelectMessage({ index: i }))
      }),
      attachment: p.part((el, attachmentIndex: number, filename: string) =>
        el
          .attr("type", "button")
          .on("click", EmailViewerMessage.SelectAttachment({ attachmentIndex, filename }))
      ),
      toggleReply: p.part((el) => el.attr("type", "button").on("click", EmailViewerMessage.ToggleReply())),
      replyInput: p.part((el) =>
        el
          .attr("data-office-email-reply-input", "true")
          .attr("value", model.replyDraft)
          .on(
            "input",
            (e: unknown) =>
              typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                ? EmailViewerMessage.EditReplyDraft({ body: e.value })
                : undefined
          )
      ),
      sendReply: p.part((el) => el.attr("type", "button").on("click", EmailViewerMessage.SendReply()))
    }
  }
})

/**
 * Headless `effect/ui` parts component for iCalendar schedules and tasks
 * ({@link calendarFromIcal}).
 *
 * @see {@link CalendarViewer} for a ready-made default view
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const Schedule = Component.define({
  name: "Schedule",
  props: Schema.Struct({
    events: Schema.Array(CalendarEventSchema),
    todos: CalendarTodoSchema.pipe(Schema.Array, Schema.optional),
    initialEvent: Schema.optional(Schema.Finite)
  }),
  model: Schema.Struct({
    selectedEventIndex: Schema.NullOr(Schema.Finite),
    query: Schema.String
  }),
  message: CalendarViewerMessage,
  events: CalendarViewerEvents
}).make({
  init: ($) => ({
    selectedEventIndex: $.props.events.length > 0
      ? clampSlideIndex($.props.initialEvent ?? 0, $.props.events.length)
      : null,
    query: ""
  }),
  update: ($, message) =>
    CalendarViewerMessage.match(message, {
      SelectEvent: ({ index }) => {
        const ev = $.props.events[index]
        if (ev === undefined) return $.model
        return $.set({ ...$.model, selectedEventIndex: index }).emit(
          CalendarViewerEvents.SelectedEvent({ index, id: ev.id, summary: ev.summary })
        )
      },
      SetQuery: ({ query }) => ({ ...$.model, query }),
      ToggleTodo: ({ index }) => {
        const td = $.props.todos?.[index]
        if (td === undefined) return $.model
        const completed = td.status !== "COMPLETED"
        return $.emit(CalendarViewerEvents.ToggledTodo({ index, id: td.id, completed }))
      }
    }),
  parts: (p, model) => {
    const q = Str.toLowerCase(Str.trim(model.query))
    const filteredEvents = Arr.filter(
      Arr.map(p.props.events, (event, index) => ({ event, index })),
      ({ event }) =>
        q.length === 0 ||
        Str.includes(q)(Str.toLowerCase(event.summary)) ||
        (event.location !== undefined && Str.includes(q)(Str.toLowerCase(event.location))) ||
        (event.description !== undefined && Str.includes(q)(Str.toLowerCase(event.description)))
    )
    const selectedEvent = model.selectedEventIndex !== null ? p.props.events[model.selectedEventIndex] : undefined
    const todos = p.props.todos ?? []
    return {
      query: model.query,
      filteredEvents,
      selectedEventIndex: model.selectedEventIndex,
      selectedEvent,
      todos,
      root: p.part((el) => el.attr("data-office-calendar-viewer", "true")),
      searchInput: p.part((el) =>
        el
          .attr("type", "search")
          .attr("data-office-calendar-search", "true")
          .attr("value", model.query)
          .on(
            "input",
            (e: unknown) =>
              typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                ? CalendarViewerMessage.SetQuery({ query: e.value })
                : undefined
          )
      ),
      eventItem: p.part((el, index: number) => {
        const active = model.selectedEventIndex === index
        return el
          .attr("type", "button")
          .attr("aria-current", active ? "true" : undefined)
          .attr("data-active", active ? "true" : undefined)
          .on("click", CalendarViewerMessage.SelectEvent({ index }))
      }),
      todoToggle: p.part((el, index: number) => {
        const td = todos[index]
        const completed = td?.status === "COMPLETED"
        return el
          .attr("type", "button")
          .attr("aria-pressed", completed ? "true" : "false")
          .on("click", CalendarViewerMessage.ToggleTodo({ index }))
      })
    }
  }
})

/**
 * Headless `effect/ui` parts component for vCard address books
 * ({@link contactsFromVcard}).
 *
 * @see {@link ContactViewer} for a ready-made default view
 *
 * @stability experimental
 * @category components
 * @since 0.14.0
 */
export const AddressBook = Component.define({
  name: "AddressBook",
  props: Schema.Struct({
    contacts: Schema.Array(ContactEntrySchema),
    initialContact: Schema.optional(Schema.Finite)
  }),
  model: Schema.Struct({
    selectedIndex: Schema.Finite,
    query: Schema.String,
    editing: Schema.Boolean,
    draftName: Schema.String,
    draftTitle: Schema.String,
    draftOrg: Schema.String,
    draftNote: Schema.String
  }),
  message: ContactViewerMessage,
  events: ContactViewerEvents
}).make({
  init: ($) => ({
    selectedIndex: clampSlideIndex($.props.initialContact ?? 0, $.props.contacts.length),
    query: "",
    editing: false,
    draftName: "",
    draftTitle: "",
    draftOrg: "",
    draftNote: ""
  }),
  update: ($, message) =>
    ContactViewerMessage.match(message, {
      SelectContact: ({ index }) => {
        const contact = $.props.contacts[index]
        if (contact === undefined) return $.model
        return $.set({ ...$.model, selectedIndex: index, editing: false }).emit(
          ContactViewerEvents.SelectedContact({ index, id: contact.id, fullName: contact.fullName })
        )
      },
      SetQuery: ({ query }) => ({ ...$.model, query }),
      ClickedLink: ({ url }) => $.emit(ContactViewerEvents.ClickedLink({ url })),
      StartEdit: () => {
        const c = $.props.contacts[clampSlideIndex($.model.selectedIndex, $.props.contacts.length)]
        if (c === undefined) return $.model
        return {
          ...$.model,
          editing: true,
          draftName: c.fullName,
          draftTitle: c.title ?? "",
          draftOrg: c.organization ?? "",
          draftNote: c.note ?? ""
        }
      },
      CancelEdit: () => ({ ...$.model, editing: false }),
      EditField: ({ field, value }) => {
        if (field === "fullName") return { ...$.model, draftName: value }
        if (field === "title") return { ...$.model, draftTitle: value }
        if (field === "organization") return { ...$.model, draftOrg: value }
        return { ...$.model, draftNote: value }
      },
      SaveEdit: () => {
        const index = clampSlideIndex($.model.selectedIndex, $.props.contacts.length)
        const c = $.props.contacts[index]
        if (c === undefined) return $.model
        return $.set({ ...$.model, editing: false }).emit(
          ContactViewerEvents.EditedContact({
            index,
            id: c.id,
            fullName: $.model.draftName,
            title: $.model.draftTitle,
            organization: $.model.draftOrg,
            note: $.model.draftNote
          })
        )
      }
    }),
  parts: (p, model) => {
    const q = Str.toLowerCase(Str.trim(model.query))
    const filteredContacts = Arr.filter(
      Arr.map(p.props.contacts, (contact, index) => ({ contact, index })),
      ({ contact }) =>
        q.length === 0 ||
        Str.includes(q)(Str.toLowerCase(contact.fullName)) ||
        (contact.organization !== undefined && Str.includes(q)(Str.toLowerCase(contact.organization))) ||
        (contact.title !== undefined && Str.includes(q)(Str.toLowerCase(contact.title))) ||
        Arr.some(contact.emails ?? [], (e) => Str.includes(q)(Str.toLowerCase(e.value)))
    )
    const selectedIndex = clampSlideIndex(model.selectedIndex, p.props.contacts.length)
    const selectedContact = p.props.contacts[selectedIndex]
    return {
      query: model.query,
      filteredContacts,
      selectedIndex,
      selectedContact,
      editing: model.editing,
      draft: {
        fullName: model.draftName,
        title: model.draftTitle,
        organization: model.draftOrg,
        note: model.draftNote
      },
      root: p.part((el) => el.attr("data-office-contact-viewer", "true")),
      searchInput: p.part((el) =>
        el
          .attr("type", "search")
          .attr("data-office-contact-search", "true")
          .attr("value", model.query)
          .on(
            "input",
            (e: unknown) =>
              typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
                ? ContactViewerMessage.SetQuery({ query: e.value })
                : undefined
          )
      ),
      contactItem: p.part((el, index: number) => {
        const active = index === selectedIndex
        return el
          .attr("type", "button")
          .attr("aria-current", active ? "true" : undefined)
          .attr("data-active", active ? "true" : undefined)
          .on("click", ContactViewerMessage.SelectContact({ index }))
      }),
      link: p.part((el, url: string) =>
        isSafeUrl(url)
          ? el.attr("href", url).on("click", ContactViewerMessage.ClickedLink({ url }), { preventDefault: true })
          : el.attr("data-office-unsafe-link", "true")
      ),
      startEdit: p.part((el) => el.attr("type", "button").on("click", ContactViewerMessage.StartEdit())),
      cancelEdit: p.part((el) => el.attr("type", "button").on("click", ContactViewerMessage.CancelEdit())),
      fieldInput: p.part((el, field: "fullName" | "title" | "organization" | "note") => {
        const val = field === "fullName"
          ? model.draftName
          : field === "title"
          ? model.draftTitle
          : field === "organization"
          ? model.draftOrg
          : model.draftNote
        return el.attr("value", val).on(
          "input",
          (e: unknown) =>
            typeof e === "object" && e !== null && "value" in e && typeof e.value === "string"
              ? ContactViewerMessage.EditField({ field, value: e.value })
              : undefined
        )
      }),
      saveEdit: p.part((el) => el.attr("type", "button").on("click", ContactViewerMessage.SaveEdit()))
    }
  }
})
