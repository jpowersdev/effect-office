/**
 * Office can save files as "Strict Open XML", the ISO 29500 form of the format. It has other
 * namespaces, writes lengths and percentages with units, and names sides `start` and `end`.
 * This rewrites parsed parts to the transitional form that the rest of the library reads.
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import { canonicalizePrefixes, elements, mapChildren } from "./xml.ts"

const strictPrefix = "http://purl.oclc.org/ooxml/"

const renamedTypes: Readonly<Record<string, string>> = {
  extendedProperties: "extended-properties",
  customProperties: "custom-properties"
}

/** `http://purl.oclc.org/ooxml/drawingml/main` is `http://schemas.openxmlformats.org/drawingml/2006/main`. */
const transitionalUri = (uri: string): string => {
  if (!Str.startsWith(strictPrefix)(uri)) return uri
  const [area, ...rest] = Str.split("/")(Str.slice(strictPrefix.length)(uri))
  return Arr.join(
    ["http://schemas.openxmlformats.org", area, "2006", ...Arr.map(rest, (part) => renamedTypes[part] ?? part)],
    "/"
  )
}

const mapAttributes = (element: Xml.Element, f: (value: string, name: string) => string): Xml.Element => {
  const attributes = Rec.map(element.attributes, f)
  return Arr.some(Rec.toEntries(attributes), ([name, value]) => element.attributes[name] !== value)
    ? { ...element, attributes }
    : element
}

const namesStrict = (element: Xml.Element): boolean =>
  Arr.some(Rec.values(element.attributes), Str.startsWith(strictPrefix))

/** Whether a part names a strict namespace on its root, or links to other parts with strict types. */
const isStrict = (root: Xml.Element): boolean =>
  namesStrict(root) || (root.name === "Relationships" && Arr.some(elements(root), namesStrict))

/** Replaces the strict namespaces, relationship types and graphic types in a part. */
const withTransitionalUris = (element: Xml.Element): Xml.Element =>
  mapChildren(
    // The target of a link is an address, and stays as it is
    mapAttributes(element, (value, name) => name === "Target" ? value : transitionalUri(value)),
    withTransitionalUris
  )

// -- Values -----------------------------------------------------------------

const pointsPerUnit: Readonly<Record<string, number>> = {
  pt: 1,
  in: 72,
  cm: 72 / 2.54,
  mm: 72 / 25.4,
  pc: 12,
  pi: 12
}

const lengthPattern = /^(-?\d+(?:\.\d+)?)(pt|in|cm|mm|pc|pi)$/
const percentPattern = /^(-?\d+(?:\.\d+)?)%$/

const scaled = (raw: string, scale: number): string =>
  Option.match(Num.parse(raw), { onNone: () => raw, onSome: (value) => String(Math.round(value * scale)) })

/** Turns a length with a unit into a count of a smaller unit. Other values stay as they are. */
const length = (value: string, perPoint: number): string => {
  const match = lengthPattern.exec(value)
  return match === null ? value : scaled(match[1]!, pointsPerUnit[match[2]!]! * perPoint)
}

const percent = (value: string, perPercent: number): string => {
  const match = percentPattern.exec(value)
  return match === null ? value : scaled(match[1]!, perPercent)
}

const twips = 20
const halfPoints = 2
const emus = 12_700

const sides: Readonly<Record<string, string>> = { start: "left", end: "right" }

// Elements whose `w:val` is a length. In others it can be text that only looks like one, such as a style's name
const halfPointValues = new Set(["w:sz", "w:szCs", "w:kern", "w:position", "w:hps", "w:hpsRaise", "w:hpsBaseText"])
const twipValues = new Set([
  "w:spacing",
  "w:trHeight",
  "w:defaultTabStop",
  "w:hyphenationZone",
  "w:drawingGridHorizontalSpacing",
  "w:drawingGridVerticalSpacing",
  "w:drawingGridHorizontalOrigin",
  "w:drawingGridVerticalOrigin"
])
const sideValues = new Set(["w:jc", "w:lvlJc", "w:tab"])
const sideParents = new Set(["w:tblBorders", "w:tcBorders", "w:tblCellMar", "w:tcMar"])

const twipAttributes = new Set([
  "w:w",
  "w:h",
  "w:top",
  "w:bottom",
  "w:left",
  "w:right",
  "w:header",
  "w:footer",
  "w:gutter",
  "w:space",
  "w:before",
  "w:after",
  "w:line",
  "w:firstLine",
  "w:hanging",
  "w:hSpace",
  "w:vSpace",
  "w:x",
  "w:y",
  "w:leftFromText",
  "w:rightFromText",
  "w:topFromText",
  "w:bottomFromText",
  "w:tblpX",
  "w:tblpY",
  "w:pos"
])

const indentNames: Readonly<Record<string, string>> = {
  "w:start": "w:left",
  "w:end": "w:right",
  "w:startChars": "w:leftChars",
  "w:endChars": "w:rightChars"
}

const textDirections: Readonly<Record<string, string>> = {
  tb: "lrTb",
  rl: "tbRl",
  lr: "btLr",
  tbV: "lrTbV",
  rlV: "tbRlV",
  lrV: "tbLrV"
}

const wordValue = (element: string, name: string, value: string): string => {
  if (name === "w:val") {
    if (halfPointValues.has(element)) return length(value, halfPoints)
    if (twipValues.has(element)) return length(value, twips)
    if (sideValues.has(element)) return sides[value] ?? value
    if (element === "w:textDirection") return textDirections[value] ?? value
    return element === "w:w" ? percent(value, 1) : value
  }
  if (element === "w:zoom") return percent(value, 1)
  // The width of a table or cell can be a percentage, which is counted in fiftieths
  return twipAttributes.has(name) ? percent(length(value, twips), 50) : value
}

const wordElement = (element: Xml.Element, parent: string): Xml.Element => {
  const side = sideParents.has(parent) ? sides[Str.slice(2)(element.name)] : undefined
  const renamed = side === undefined ? element : { ...element, name: `w:${side}` }
  const indented = element.name === "w:ind"
    ? { ...renamed, attributes: Rec.mapKeys(element.attributes, (name) => indentNames[name] ?? name) }
    : renamed
  return mapAttributes(indented, (value, name) => wordValue(element.name, name, value))
}

// These hold text that someone typed
const textAttributes = new Set(["name", "descr", "title", "typeface"])

const drawingValue = (element: string, name: string, value: string): string => {
  if (textAttributes.has(name)) return value
  // Letter spacing is in hundredths of a point, unlike other lengths
  if (name === "spc") return length(value, 100)
  // Charts count whole percents, and drawings count thousandths of them
  return percent(length(value, emus), Str.startsWith("c:")(element) ? 1 : 1000)
}

const isDrawing = (name: string): boolean => /^(a|c|p|pic|wp|xdr|cdr|dgm|wps|wpg|cs):/.test(name)

const withTransitionalValues = (root: Xml.Element): Xml.Element => {
  const visit = (parent: string) => (element: Xml.Element): Xml.Element =>
    mapChildren(
      Str.startsWith("w:")(element.name)
        ? wordElement(element, parent)
        : isDrawing(element.name)
        ? mapAttributes(element, (value, name) => drawingValue(element.name, name, value))
        : element,
      visit(element.name)
    )
  return visit("")({
    ...root,
    attributes: Rec.filter(root.attributes, (_, name) => !/^(\w+:)?conformance$/.test(name))
  })
}

/** Rewrites a strict part to its transitional form, and returns any other part as it is. */
export const toTransitional = (root: Xml.Element): Xml.Element =>
  isStrict(root) ? withTransitionalValues(canonicalizePrefixes(withTransitionalUris(root))) : root
