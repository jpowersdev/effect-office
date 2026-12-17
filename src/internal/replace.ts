import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Str from "effect/String"
import { elements, mapChildren, ownText } from "./xml.ts"

/** How a format spells a paragraph whose text is split into runs. */
export interface Markup {
  readonly paragraph: string
  readonly text: string
  /** Elements that matches do not cross, such as line breaks. */
  readonly breaks: ReadonlyArray<string>
  /** Elements that hold no text, such as paragraph properties. */
  readonly skip: ReadonlyArray<string>
  readonly make: (text: string) => Xml.Element
}

/**
 * Replaces matches in the concatenation of `runs`, keeping each other character
 * in its run. A match takes the run it starts in, and does not cross a `null`.
 */
export const replaceAcross = (
  runs: ReadonlyArray<string | null>,
  search: string,
  replacement: string
): ReadonlyArray<string | null> => {
  const out = Arr.map(runs, (run) => run === null ? null : "")
  let joined = ""
  // The run that each character of `joined` came from
  let owner: Array<number> = []
  const flush = () => {
    let at = 0
    while (at < joined.length) {
      if (Str.slice(at, at + search.length)(joined) === search) {
        out[owner[at]!] += replacement
        at += search.length
      } else {
        out[owner[at]!] += joined[at]!
        at++
      }
    }
    joined = ""
    owner = []
  }
  for (const [index, run] of runs.entries()) {
    if (run === null) {
      flush()
      continue
    }
    joined += run
    for (let n = 0; n < run.length; n++) owner.push(index)
  }
  flush()
  return out
}

/** Replaces text in every paragraph under `element`, sharing whatever did not change. */
export const replaceText = (
  element: Xml.Element,
  markup: Markup,
  search: string,
  replacement: string
): Xml.Element => {
  if (search === "") return element
  const replaceIn = (node: Xml.Element): Xml.Element =>
    node.name === markup.paragraph ? replaceInParagraph(node) : mapChildren(node, replaceIn)

  const replaceInParagraph = (paragraph: Xml.Element): Xml.Element => {
    const runs: Array<string | null> = []
    const collect = (node: Xml.Element): void => {
      if (node.name === markup.text) runs.push(ownText(node))
      else if (Arr.contains(markup.breaks, node.name)) runs.push(null)
      // Text boxes nest paragraphs in a paragraph; those are replaced on their own
      else if (node.name !== markup.paragraph && !Arr.contains(markup.skip, node.name)) {
        Arr.forEach(elements(node), collect)
      }
    }
    Arr.forEach(elements(paragraph), collect)
    const replaced = replaceAcross(runs, search, replacement)

    let index = 0
    const rebuild = (node: Xml.Element): Xml.Element => {
      if (node.name === markup.paragraph) return replaceInParagraph(node)
      if (Arr.contains(markup.skip, node.name)) return node
      if (Arr.contains(markup.breaks, node.name)) {
        index++
        return node
      }
      if (node.name !== markup.text) return mapChildren(node, rebuild)
      const next = replaced[index]
      const same = next === runs[index]
      index++
      return same || typeof next !== "string" ? node : markup.make(next)
    }
    return mapChildren(paragraph, rebuild)
  }
  return replaceIn(element)
}
