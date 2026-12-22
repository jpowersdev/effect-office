/**
 * Page annotations, signature fields and painted images, read from a parsed PDF and placed
 * in the page as a viewer shows it.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type * as DateTime from "effect/DateTime"
import * as Str from "effect/String"
import { parsePdfDate } from "./pdfMetadata.ts"
import { decodePdfString, isArray, isDict, isName, isRef, isString, type PdfDict, type PdfValue } from "./pdfObjects.ts"
import type { PaintedImage } from "./pdfText.ts"
import { type Bounds, type Rect, viewBounds, viewTransform } from "./pdfTextLayout.ts"

type Resolve = (value: PdfValue | undefined) => PdfValue | undefined

export const resolver = (objects: ReadonlyMap<number, PdfValue>): Resolve => (value) => {
  let current = value
  for (let i = 0; i < 32 && isRef(current); i++) current = objects.get(current.id)
  return isRef(current) ? undefined : current
}

const textOf = (value: PdfValue | undefined): string | undefined => {
  if (!isString(value)) return undefined
  const text = Str.trim(decodePdfString(value))
  return text.length > 0 ? text : undefined
}

const numbersOf = (value: PdfValue | undefined, resolve: Resolve): ReadonlyArray<number> =>
  isArray(value) ?
    Arr.flatMap(value.items, (item) => {
      const n = resolve(item)
      return typeof n === "number" ? [n] : []
    }) :
    []

// -- Destinations ------------------------------------------------------------------

/** Looks a name up in a name tree, depth-limited. */
const nameTreeLookup = (
  node: PdfValue | undefined,
  name: string,
  resolve: Resolve,
  depth = 0
): PdfValue | undefined => {
  const dict = resolve(node)
  if (!isDict(dict) || depth > 32) return undefined
  const names = resolve(dict.entries.get("Names"))
  if (isArray(names)) {
    for (let i = 0; i + 1 < names.items.length; i += 2) {
      const key = resolve(names.items[i])
      if (isString(key) && decodePdfString(key) === name) return resolve(names.items[i + 1])
    }
  }
  const kids = resolve(dict.entries.get("Kids"))
  if (!isArray(kids)) return undefined
  for (const kid of kids.items) {
    const kidDict = resolve(kid)
    const limits = isDict(kidDict) ? resolve(kidDict.entries.get("Limits")) : undefined
    if (isArray(limits)) {
      const [low, high] = Arr.map(limits.items, (item) => {
        const v = resolve(item)
        return isString(v) ? decodePdfString(v) : ""
      })
      if (low !== undefined && high !== undefined && (name < low || name > high)) continue
    }
    const found = nameTreeLookup(kid, name, resolve, depth + 1)
    if (found !== undefined) return found
  }
  return undefined
}

/** The page object a destination points to: an explicit array, or a name looked up in the catalog. */
const destinationPage = (
  dest: PdfValue | undefined,
  catalog: PdfDict | undefined,
  resolve: Resolve
): number | undefined => {
  const value = resolve(dest)
  if (isArray(value)) {
    const first = value.items[0]
    return isRef(first) ? first.id : undefined
  }
  const name = isName(value) ? value.value : isString(value) ? decodePdfString(value) : undefined
  if (name === undefined || catalog === undefined) return undefined
  const fromDests = resolve(catalog.entries.get("Dests"))
  const names = resolve(catalog.entries.get("Names"))
  const target = (isDict(fromDests) ? resolve(fromDests.entries.get(name)) : undefined) ??
    (isDict(names) ? nameTreeLookup(names.entries.get("Dests"), name, resolve) : undefined)
  // A named destination is an array, or a dictionary with the array under /D
  const array = isDict(target) ? resolve(target.entries.get("D")) : target
  return isArray(array) && isRef(array.items[0]) ? array.items[0].id : undefined
}

// -- Annotations -------------------------------------------------------------------

export interface AnnotationData extends Bounds {
  readonly type: string
  readonly contents?: string | undefined
  readonly author?: string | undefined
  readonly modified?: DateTime.Utc | undefined
  readonly uri?: string | undefined
  readonly destination?: number | undefined
  readonly field?: string | undefined
  readonly hidden: boolean
}

/** A field's full name: its partial names joined with dots, from the root field down. */
export const fieldName = (dict: PdfDict, resolve: Resolve): string | undefined => {
  const parts: Array<string> = []
  let node: PdfValue | undefined = dict
  for (let depth = 0; depth < 64 && isDict(node); depth++) {
    const t = textOf(resolve(node.entries.get("T")))
    if (t !== undefined) parts.unshift(t)
    node = resolve(node.entries.get("Parent"))
  }
  return parts.length > 0 ? Arr.join(parts, ".") : undefined
}

/**
 * Reads a page's annotations. `pageNumber` maps a page object to its number in the
 * document, for link destinations.
 */
export const pageAnnotations = (
  objects: ReadonlyMap<number, PdfValue>,
  pageId: number,
  rootId: number | undefined,
  box: Rect,
  rotation: number,
  pageNumber: (pageId: number) => number | undefined
): ReadonlyArray<AnnotationData> => {
  const resolve = resolver(objects)
  const page = resolve(objects.get(pageId))
  const annots = isDict(page) ? resolve(page.entries.get("Annots")) : undefined
  if (!isArray(annots)) return []
  const root = rootId === undefined ? undefined : resolve(objects.get(rootId))
  const catalog = isDict(root) ? root : undefined
  const view = viewTransform(box, rotation)
  return Arr.flatMap(annots.items, (item) => {
    const dict = resolve(item)
    if (!isDict(dict)) return []
    const subtype = resolve(dict.entries.get("Subtype"))
    const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = numbersOf(resolve(dict.entries.get("Rect")), resolve)
    const flags = resolve(dict.entries.get("F"))
    const action = resolve(dict.entries.get("A"))
    const actionType = isDict(action) ? resolve(action.entries.get("S")) : undefined
    const uri = isDict(action) && isName(actionType) && actionType.value === "URI"
      ? textOf(resolve(action.entries.get("URI")))
      : undefined
    const goTo = isDict(action) && isName(actionType) && actionType.value === "GoTo"
      ? action.entries.get("D")
      : undefined
    const target = destinationPage(dict.entries.get("Dest") ?? goTo, catalog, resolve)
    const modified = textOf(resolve(dict.entries.get("M")))
    const type = isName(subtype) ? subtype.value : "Unknown"
    const annotation: AnnotationData = {
      type,
      ...viewBounds(view, [[x0, y0], [x1, y1]]),
      contents: textOf(resolve(dict.entries.get("Contents"))),
      author: textOf(resolve(dict.entries.get("T"))),
      modified: modified === undefined ? undefined : parsePdfDate(modified),
      uri,
      destination: target === undefined ? undefined : pageNumber(target),
      field: type === "Widget" ? fieldName(dict, resolve) : undefined,
      // Flag bit 2 hides the annotation
      hidden: typeof flags === "number" && (flags & 2) !== 0
    }
    // A widget's T is its field name, not an author
    return [type === "Widget" ? { ...annotation, author: undefined } : annotation]
  })
}

// -- Signatures --------------------------------------------------------------------

export interface SignatureData {
  readonly field: string
  readonly signed: boolean
  readonly signer?: string | undefined
  readonly date?: DateTime.Utc | undefined
  readonly reason?: string | undefined
  readonly location?: string | undefined
  readonly contactInfo?: string | undefined
  readonly subFilter?: string | undefined
  /** The page object of the field's widget, when the file says. */
  readonly pageId?: number | undefined
  /** The widget annotations' object numbers, to find the field on a page. */
  readonly widgetIds: ReadonlyArray<number>
}

/** Lists the signature fields of a document's AcroForm. */
export const signatureFields = (
  objects: ReadonlyMap<number, PdfValue>,
  rootId: number
): ReadonlyArray<SignatureData> => {
  const resolve = resolver(objects)
  const root = resolve(objects.get(rootId))
  const acroForm = isDict(root) ? resolve(root.entries.get("AcroForm")) : undefined
  const fields = isDict(acroForm) ? resolve(acroForm.entries.get("Fields")) : undefined
  if (!isArray(fields)) return []
  const out: Array<SignatureData> = []
  const visited = new Set<number>()
  const walk = (ref: PdfValue, inheritedType: string | undefined, depth: number) => {
    if (depth > 64) return
    if (isRef(ref)) {
      if (visited.has(ref.id)) return
      visited.add(ref.id)
    }
    const dict = resolve(ref)
    if (!isDict(dict)) return
    const ft = resolve(dict.entries.get("FT"))
    const type = isName(ft) ? ft.value : inheritedType
    const kids = resolve(dict.entries.get("Kids"))
    const kidDicts = isArray(kids) ? kids.items : []
    const childFields = Arr.filter(kidDicts, (kid) => {
      const kidDict = resolve(kid)
      return isDict(kidDict) && kidDict.entries.has("T")
    })
    if (childFields.length > 0) {
      for (const kid of childFields) walk(kid, type, depth + 1)
      return
    }
    if (type !== "Sig") return
    const name = fieldName(dict, resolve)
    if (name === undefined) return
    // The field is its own widget, or its kids are
    const widgets = kidDicts.length > 0 ? kidDicts : [ref]
    const widgetIds = Arr.flatMap(widgets, (w) => isRef(w) ? [w.id] : [])
    const firstWidget = resolve(widgets[0])
    const pageRef = isDict(firstWidget) ? firstWidget.entries.get("P") : undefined
    const value = resolve(dict.entries.get("V"))
    const signature = isDict(value) ? value : undefined
    const entry = (key: string) => signature === undefined ? undefined : textOf(resolve(signature.entries.get(key)))
    const date = entry("M")
    const subFilter = signature === undefined ? undefined : resolve(signature.entries.get("SubFilter"))
    out.push({
      field: name,
      signed: signature !== undefined,
      signer: entry("Name"),
      date: date === undefined ? undefined : parsePdfDate(date),
      reason: entry("Reason"),
      location: entry("Location"),
      contactInfo: entry("ContactInfo"),
      subFilter: isName(subFilter) ? subFilter.value : undefined,
      pageId: isRef(pageRef) ? pageRef.id : undefined,
      widgetIds
    })
  }
  for (const field of fields.items) walk(field, undefined, 0)
  return out
}

// -- Images ------------------------------------------------------------------------

export interface ImageData extends Bounds {
  readonly name: string | undefined
  readonly inline: boolean
  readonly pixelWidth: number
  readonly pixelHeight: number
  readonly bitsPerComponent: number | undefined
  readonly colorSpace: string | undefined
  readonly mask: boolean
  readonly format: "jpeg" | "jpeg2000" | "jbig2" | "ccitt" | "raw"
  readonly filters: ReadonlyArray<string>
  readonly data: Uint8Array
}

const formats: Readonly<Record<string, ImageData["format"]>> = {
  DCTDecode: "jpeg",
  JPXDecode: "jpeg2000",
  JBIG2Decode: "jbig2",
  CCITTFaxDecode: "ccitt"
}

/** Places painted images in the page as shown. */
export const placeImages = (
  images: ReadonlyArray<PaintedImage>,
  box: Rect,
  rotation: number
): ReadonlyArray<ImageData> => {
  const view = viewTransform(box, rotation)
  return Arr.map(images, (image) => {
    const [a, b, c, d, e, f] = image.ctm
    // The image fills the unit square, which the matrix maps onto the page
    const corners = Arr.map(
      [[0, 0], [1, 0], [0, 1], [1, 1]] as const,
      ([x, y]) => [a * x + c * y + e, b * x + d * y + f] as const
    )
    const last = image.filters[image.filters.length - 1]
    return {
      ...viewBounds(view, corners),
      name: image.name,
      inline: image.inline,
      pixelWidth: image.pixelWidth,
      pixelHeight: image.pixelHeight,
      bitsPerComponent: image.bitsPerComponent,
      colorSpace: image.colorSpace,
      mask: image.mask,
      format: (last === undefined ? undefined : formats[last]) ?? "raw",
      filters: image.filters,
      data: image.data
    }
  })
}
