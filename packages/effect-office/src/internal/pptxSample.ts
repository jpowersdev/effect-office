/**
 * Text that replaces other text and keeps its look: the paragraph and run formatting of
 * the text that was there, under whatever the new text sets itself.
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Equal from "effect/Equal"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import { child, childrenNamed, el, elements, mapChildren, ownText } from "./xml.ts"

/** The formatting that new paragraphs of one list level take: an `a:pPr` and an `a:rPr`. */
export interface Sample {
  readonly paragraph: Xml.Element
  readonly run: Xml.Element
}

// Children of each kind of properties in schema order; one of each group at most
const paragraphGroups: ReadonlyArray<ReadonlyArray<string>> = [
  ["a:lnSpc"],
  ["a:spcBef"],
  ["a:spcAft"],
  ["a:buClrTx", "a:buClr"],
  ["a:buSzTx", "a:buSzPct", "a:buSzPts"],
  ["a:buFontTx", "a:buFont"],
  ["a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip"],
  ["a:tabLst"]
]

const runGroups: ReadonlyArray<ReadonlyArray<string>> = [
  ["a:ln"],
  ["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"],
  ["a:effectLst", "a:effectDag"],
  ["a:highlight"],
  ["a:uLnTx", "a:uLn"],
  ["a:uFillTx", "a:uFill"],
  ["a:latin"],
  ["a:ea"],
  ["a:cs"],
  ["a:sym"],
  ["a:rtl"]
]

// What an editor notes about a run, which says nothing of how it looks
const notFormatting: ReadonlyArray<string> = ["dirty", "err", "smtClean", "smtId", "bmk"]

const pick = (element: Xml.Element | undefined, group: ReadonlyArray<string>): Xml.Element | undefined =>
  element === undefined ? undefined : Arr.filter(elements(element), (node) => Arr.contains(group, node.name))[0]

/** The formatting all of a paragraph's text has in common, so that one bold word does not make the rest bold. */
const sharedRun = (paragraph: Xml.Element): Xml.Element => {
  const empty = el("a:rPr")
  const runs = Arr.filter(
    elements(paragraph),
    (node) => (node.name === "a:r" || node.name === "a:fld") && Str.isNonEmpty(Str.trim(ownText(child(node, "a:t"))))
  )
  const properties = runs.length === 0
    ? [child(paragraph, "a:endParaRPr") ?? empty]
    : Arr.map(runs, (run) => child(run, "a:rPr") ?? empty)
  const first = properties[0]!
  return el(
    "a:rPr",
    Rec.filter(
      first.attributes,
      (value, name) =>
        !Arr.contains(notFormatting, name) && Arr.every(properties, (other) => other.attributes[name] === value)
    ),
    Arr.flatMap(runGroups, (group) => {
      const found = pick(first, group)
      return found !== undefined && Arr.every(properties, (other) => Equal.equals(pick(other, group), found))
        ? [found]
        : []
    })
  )
}

/** The formatting of the first paragraph at each list level of a text body. */
export const samplesOf = (body: Xml.Element | undefined): ReadonlyMap<number, Sample> => {
  const samples = new Map<number, Sample>()
  for (const paragraph of body === undefined ? [] : childrenNamed(body, "a:p")) {
    const properties = child(paragraph, "a:pPr")
    const level = Number(properties?.attributes.lvl ?? "0")
    if (samples.has(level)) continue
    samples.set(level, {
      paragraph: el(
        "a:pPr",
        properties?.attributes ?? {},
        Arr.flatMap(paragraphGroups, (group) => Option.toArray(Option.fromUndefinedOr(pick(properties, group))))
      ),
      run: sharedRun(paragraph)
    })
  }
  return samples
}

const overlay = (
  base: Xml.Element,
  own: Xml.Element | undefined,
  name: string,
  groups: ReadonlyArray<ReadonlyArray<string>>
): Xml.Element =>
  el(
    name,
    { ...base.attributes, ...own?.attributes },
    Arr.flatMap(groups, (group) => Option.toArray(Option.fromUndefinedOr(pick(own, group) ?? pick(base, group))))
  )

/** A written paragraph with the formatting of a sample wherever it sets none itself. */
export const applySample = (paragraph: Xml.Element, sample: Sample | undefined): Xml.Element => {
  if (sample === undefined) return paragraph
  const run = (own: Xml.Element, name: string): Xml.Element => {
    const merged = overlay(sample.run, own, name, runGroups)
    // The language is that of the text that was there, as every run is written with one
    return sample.run.attributes.lang === undefined
      ? merged
      : { ...merged, attributes: { ...merged.attributes, lang: sample.run.attributes.lang } }
  }
  const properties = overlay(sample.paragraph, child(paragraph, "a:pPr"), "a:pPr", paragraphGroups)
  const content = Arr.filter(elements(paragraph), (node) => node.name !== "a:pPr")
  return el("a:p", paragraph.attributes, [
    ...(Rec.isEmptyRecord(properties.attributes) && properties.children.length === 0 ? [] : [properties]),
    ...Arr.map(content, (node) =>
      node.name === "a:endParaRPr"
        ? run(node, "a:endParaRPr")
        : mapChildren(node, (inner) => inner.name === "a:rPr" ? run(inner, "a:rPr") : inner))
  ])
}

/** A sample as the `a:lvlNpPr` that would give its level the same formatting. */
export const sampleLevel = (sample: Sample): Xml.Element =>
  el("a:pPr", sample.paragraph.attributes, [
    ...sample.paragraph.children,
    el("a:defRPr", sample.run.attributes, sample.run.children)
  ])
