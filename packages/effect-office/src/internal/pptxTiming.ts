/**
 * Keeps a slide's animations in step with shapes whose content was replaced.
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import { child, descend, descendants, elements, withChildren } from "./xml.ts"

/** The number of paragraphs each replaced shape has now, by shape id; none when it no longer holds text. */
export type Replaced = ReadonlyMap<string, number | undefined>

const containers: ReadonlyArray<string> = ["p:par", "p:seq", "p:excl"]
// Lists, and the wrappers around them, that cannot be left empty
const lists: ReadonlyArray<string> = [
  "p:tnLst",
  "p:childTnLst",
  "p:subTnLst",
  "p:bldLst",
  "mc:Choice",
  "mc:Fallback",
  "mc:AlternateContent"
]

/** Whether an animated part of a shape is gone: a paragraph past the last, or a piece of a chart or table. */
const isGone = (target: Xml.Element, paragraphs: number | undefined): boolean => {
  const part = elements(target)[0]
  if (part === undefined) return false
  if (paragraphs === undefined) return true
  if (part.name === "p:bg") return false
  const last = Num.parse(descend(target, "p:txEl", "p:pRg")?.attributes.end ?? "")
  return Option.isNone(last) || last.value >= paragraphs
}

/**
 * Removes the steps that animate something a replaced shape no longer has, and
 * whatever that leaves empty. Steps for whole shapes stay, as a shape keeps its id.
 */
export const pruneTiming = (root: Xml.Element, replaced: Replaced): Xml.Element | undefined => {
  const visit = (node: Xml.Element): Xml.Element | undefined => {
    const behavior = descend(node, "p:cBhvr", "p:tgtEl", "p:spTgt")
    if (behavior !== undefined && replaced.has(behavior.attributes.spid ?? "")) {
      // A command plays the sound or video that was there
      if (node.name === "p:cmd" || isGone(behavior, replaced.get(behavior.attributes.spid!))) return undefined
    }
    const media = descend(node, "p:cMediaNode", "p:tgtEl", "p:spTgt")
    if (media !== undefined && replaced.has(media.attributes.spid ?? "")) return undefined
    const kept = visitChildren(node)
    if (kept === node) return node
    if (Arr.contains(lists, node.name) && elements(kept).length === 0) return undefined
    const lost = (...path: ReadonlyArray<string>) =>
      descend(node, ...path) !== undefined && descend(kept, ...path) === undefined
    if (Arr.contains(containers, node.name) && lost("p:cTn", "p:childTnLst")) return undefined
    return node.name === "p:timing" && lost("p:tnLst") ? undefined : kept
  }
  const visitChildren = (node: Xml.Element): Xml.Element => {
    let changed = false
    const children = Arr.flatMap(node.children, (item): ReadonlyArray<Xml.Element | string> => {
      if (typeof item === "string") return [item]
      const next = visit(item)
      if (next !== item) changed = true
      return next === undefined ? [] : [next]
    })
    return changed ? withChildren(node, children) : node
  }

  const pruned = visit(root)
  if (pruned === undefined) return undefined
  // How a shape's text builds up is only said of shapes whose text is still animated
  const animated = new Set(Arr.map(descendants(pruned, "p:spTgt"), (target) => target.attributes.spid))
  const dropBuilds = (node: Xml.Element): Xml.Element => {
    const children = Arr.flatMap(node.children, (item): ReadonlyArray<Xml.Element | string> => {
      if (typeof item === "string") return [item]
      if (item.name !== "p:bldLst") return [dropBuilds(item)]
      const builds = Arr.filter(elements(item), (build) => {
        const spid = build.attributes.spid ?? ""
        return !replaced.has(spid) ||
          (build.name === "p:bldP" && replaced.get(spid) !== undefined && animated.has(spid))
      })
      return builds.length === 0 ? [] : [withChildren(item, builds)]
    })
    return withChildren(node, children)
  }
  return descendants(pruned, "p:bldLst").length === 0 && child(pruned, "p:bldLst") === undefined
    ? pruned
    : dropBuilds(pruned)
}
