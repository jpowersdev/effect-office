import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import {
  type Atom,
  childrenOf,
  emptyRow,
  functionName,
  isEmpty,
  isFunctionName,
  isIntegral,
  isLarge,
  isOperator,
  type MathNode,
  maxDepth,
  operandLength,
  parseTex,
  readCharacters,
  row,
  shownVariant,
  type Table,
  toTex,
  type Variant
} from "./math.ts"
import { child, childrenNamed, descendants, el, elements, ownText } from "./xml.ts"

// Equations in Word documents and PowerPoint slides (Office Math, `m:oMath`).

export const mathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math"

// -- Reading ----------------------------------------------------------------

const valueOf = (properties: Xml.Element | undefined, name: string): string | undefined =>
  child(properties, name)?.attributes["m:val"]

/** Whether a property is on: it is when it is there without a value. */
const isOn = (properties: Xml.Element | undefined, name: string): boolean => {
  const property = child(properties, name)
  if (property === undefined) return false
  const value = property.attributes["m:val"]
  return value === undefined || value === "1" || value === "on" || value === "true"
}

const scripts: Readonly<Record<string, Variant>> = {
  script: "script",
  fraktur: "fraktur",
  "double-struck": "double-struck",
  "sans-serif": "sans",
  monospace: "mono"
}
const styles: Readonly<Record<string, Variant>> = { p: "normal", b: "bold", bi: "bold-italic" }

const removed = new Set(["w:del", "w:moveFrom", "m:ctrlPr", "w:rPr", "m:rPr"])

const readRun = (run: Xml.Element): ReadonlyArray<MathNode> => {
  const text = Arr.join(
    Arr.map(
      Arr.filter(elements(run), ({ name }) => name === "m:t" || name === "w:t" || name === "a:t"),
      ownText
    ),
    ""
  )
  if (text.length === 0) return []
  const properties = child(run, "m:rPr")
  const style = valueOf(properties, "m:sty")
  if (isOn(properties, "m:nor")) {
    const format = child(run, "w:rPr")
    const has = (name: string) => {
      const property = child(format, name)
      return property !== undefined && !/^(?:0|false|off|none)$/.test(property.attributes["w:val"] ?? "1")
    }
    const isBold = has("w:b") || style === "b" || style === "bi"
    return [{ _tag: "Text", text, ...(isBold ? { style: "bold" } : has("w:i") ? { style: "italic" } : {}) }]
  }
  if (style === "p" && isFunctionName(Str.trim(text))) return [functionName(Str.trim(text))]
  const script = scripts[valueOf(properties, "m:scr") ?? ""]
  return readCharacters(text, script ?? styles[style ?? ""])
}

/** Spaces typed around operators, which have space of their own. */
const withoutTypedSpaces = (nodes: ReadonlyArray<MathNode>): ReadonlyArray<MathNode> =>
  Arr.filter(nodes, (node, index) =>
    !(node._tag === "Space" && node.width === 0.25 &&
      (index === 0 || index === nodes.length - 1 || isPlainOperator(nodes[index - 1]) ||
        isPlainOperator(nodes[index + 1]))))

const isPlainOperator = (node: MathNode | undefined): boolean => node?._tag === "Atom" && node.kind === "operator"

/** The children of a function name as a name, when that is what they spell. */
const readName = (node: MathNode): MathNode => {
  if (node._tag === "Scripts" || node._tag === "Stack") return { ...node, base: readName(node.base) }
  const items = childrenOf(node)
  const isWord = items.length > 1 && Arr.every(items, (item) => item._tag === "Atom" && item.kind === "letter")
  if (isWord) return functionName(Arr.join(Arr.map(items as ReadonlyArray<Atom>, (item) => item.text), ""))
  return node._tag === "Text" ? functionName(Str.trim(node.text)) : node
}

const splitCells = (node: MathNode): ReadonlyArray<MathNode> => {
  const cells: Array<Array<MathNode>> = [[]]
  for (const item of childrenOf(node)) {
    if (isOperator(item, "&")) cells.push([])
    else cells[cells.length - 1]!.push(item)
  }
  return Arr.map(cells, row)
}

const readElement = (element: Xml.Element, depth: number): ReadonlyArray<MathNode> => {
  if (depth > maxDepth) {
    const text = Arr.join(Arr.map(descendants(element, "m:t"), ownText), "")
    return text === "" ? [] : [{ _tag: "Text", text }]
  }
  const local = Str.slice(2)(element.name)
  const properties = child(element, `${element.name}Pr`)
  const readChild = (parent: Xml.Element | undefined): MathNode =>
    parent === undefined ? emptyRow : readChildren(parent, depth + 1)
  const part = (name: string): MathNode => readChild(child(element, name))
  const optional = (key: "sub" | "sup", node: MathNode) => isEmpty(node) ? {} : { [key]: node }
  if (!Str.startsWith("m:")(element.name)) {
    return removed.has(element.name) ? [] : childrenOf(readChildren(element, depth + 1))
  }
  switch (local) {
    case "r":
      return readRun(element)
    case "f": {
      const type = valueOf(properties, "m:type")
      return [{
        _tag: "Fraction",
        numerator: part("m:num"),
        denominator: part("m:den"),
        line: type === "noBar" ? "none" : type === "lin" || type === "skw" ? "slash" : "bar"
      }]
    }
    case "rad": {
      const index = isOn(properties, "m:degHide") ? emptyRow : part("m:deg")
      return [{ _tag: "Root", body: part("m:e"), ...(isEmpty(index) ? {} : { index }) }]
    }
    case "sSup":
    case "sSub":
    case "sSubSup":
      return [{
        _tag: "Scripts",
        base: part("m:e"),
        ...optional("sub", part("m:sub")),
        ...optional("sup", part("m:sup"))
      }]
    case "sPre":
      return [{
        _tag: "PreScripts",
        base: part("m:e"),
        ...optional("sub", part("m:sub")),
        ...optional("sup", part("m:sup"))
      }]
    case "nary": {
      const symbol = child(properties, "m:chr") === undefined ? "∫" : valueOf(properties, "m:chr") ?? ""
      const base = row(readCharacters(symbol))
      const sub = isOn(properties, "m:subHide") ? emptyRow : part("m:sub")
      const sup = isOn(properties, "m:supHide") ? emptyRow : part("m:sup")
      const isAbove = valueOf(properties, "m:limLoc") === "undOvr"
      const operator: MathNode = isEmpty(sub) && isEmpty(sup) ? base : {
        _tag: "Scripts",
        base,
        ...optional("sub", sub),
        ...optional("sup", sup),
        ...(isAbove && isLarge(base) && isIntegral(base) ? { limits: true } : {})
      }
      return [operator, ...childrenOf(part("m:e"))]
    }
    case "d": {
      const delimiter = (name: string, usual: string): string => {
        const given = child(properties, name)
        const node = given === undefined ? undefined : row(readCharacters(given.attributes["m:val"] ?? ""))
        return node === undefined ? usual : node._tag === "Atom" ? node.text : ""
      }
      const open = delimiter("m:begChr", "(")
      const close = delimiter("m:endChr", ")")
      const parts = Arr.map(childrenNamed(element, "m:e"), readChild)
      const only = parts.length === 1 ? parts[0]! : undefined
      const isCases = only?._tag === "Table" && ((open === "{" && close === "") || (open === "" && close === "}"))
      return [{
        _tag: "Fenced",
        open,
        close,
        separator: parts.length > 1 ? delimiter("m:sepChr", "|") : "",
        parts: isCases ? [{ _tag: "Table", kind: "cases", rows: only.rows }] : parts
      }]
    }
    case "m": {
      const columns = Arr.flatMap(childrenNamed(child(properties, "m:mcs") ?? el(""), "m:mc"), (column) => {
        const format = child(column, "m:mcPr")
        const count = Num.clamp(Number(valueOf(format, "m:count") ?? 1) || 1, { minimum: 1, maximum: 64 })
        const align = valueOf(format, "m:mcJc")
        return Arr.makeBy(Math.trunc(count), () => align === "left" || align === "right" ? align : "center" as const)
      })
      return [{
        _tag: "Table",
        kind: "matrix",
        rows: Arr.map(childrenNamed(element, "m:mr"), (line) => Arr.map(childrenNamed(line, "m:e"), readChild)),
        ...(Arr.some(columns, (align) => align !== "center") ? { align: columns } : {})
      }]
    }
    case "eqArr": {
      const lines = Arr.map(childrenNamed(element, "m:e"), readChild)
      // Word puts the number of an equation after a `#`, in an array of one line
      if (lines.length === 1) {
        const items = childrenOf(lines[0]!)
        const at = Arr.findFirstIndex(items, (item) => isOperator(item, "#"))
        if (Option.isSome(at)) {
          const tag = toPlainTag(Arr.drop(items, at.value + 1))
          return [...Arr.take(items, at.value), ...(tag === "" ? [] : [{ _tag: "Tag" as const, text: tag }])]
        }
      }
      const rows = Arr.map(lines, splitCells)
      if (rows.length === 1) return rows[0]!
      return [{
        _tag: "Table",
        kind: Arr.every(rows, (cells) => cells.length === 1) ? "gathered" : "aligned",
        rows
      }]
    }
    case "func": {
      const name = readName(part("m:fName"))
      return [...childrenOf(name), ...childrenOf(part("m:e"))]
    }
    case "limLow":
    case "limUpp": {
      const base = part("m:e")
      const limit = part("m:lim")
      const isOver = local === "limUpp"
      if (isOperator(limit, isOver ? "⏞" : "⏟")) {
        return [{ _tag: "Brace", base, position: isOver ? "over" : "under" }]
      }
      if (base._tag === "Brace" && base.label === undefined && (base.position === "over") === isOver) {
        return [{ ...base, label: limit }]
      }
      // Italic letters are only a name when they spell a known one: `ab` with something over it is a product
      const read = readName(base)
      const name = base._tag === "Name" || (read._tag === "Name" && isFunctionName(read.text)) ? read : base
      if (isLarge(base) || (base._tag !== "Text" && name._tag === "Name")) {
        return [{
          _tag: "Scripts",
          base: name._tag === "Name" ? { ...name, limits: true } : base,
          [isOver ? "sup" : "sub"]: limit,
          ...(isLarge(base) && isIntegral(base) ? { limits: true } : {})
        }]
      }
      return base._tag === "Stack" && base[isOver ? "over" : "under"] === undefined
        ? [{ ...base, [isOver ? "over" : "under"]: limit }]
        : [{ _tag: "Stack", base, [isOver ? "over" : "under"]: limit }]
    }
    case "acc": {
      const given = child(properties, "m:chr")
      const mark = given === undefined ? "\u0302" : given.attributes["m:val"] ?? ""
      const base = part("m:e")
      return mark === "" ? childrenOf(base) : [{ _tag: "Accent", base, mark: marks.get(mark) ?? mark }]
    }
    case "bar":
      return [{ _tag: "Accent", base: part("m:e"), mark: valueOf(properties, "m:pos") === "top" ? "\u0305" : "\u0332" }]
    case "groupChr": {
      const base = part("m:e")
      const symbol = child(properties, "m:chr") === undefined ? "⏟" : valueOf(properties, "m:chr") ?? ""
      const position = valueOf(properties, "m:pos") === "top" ? "over" as const : "under" as const
      if (symbol === "⏞" || symbol === "⏟") return [{ _tag: "Brace", base, position }]
      const sign = row(readCharacters(symbol))
      // An arrow with something over it is written as an arrow under a base
      return [
        position === "over" || isEmpty(sign) || !/^[←→↔⇐⇒⇔]$/.test(symbol)
          ? { _tag: "Stack", base, [position]: sign }
          : { _tag: "Stack", base: sign, over: base }
      ]
    }
    case "borderBox": {
      const isUp = isOn(properties, "m:strikeBLTR")
      const isDown = isOn(properties, "m:strikeTLBR")
      const isHidden = Arr.every(
        ["m:hideTop", "m:hideBot", "m:hideLeft", "m:hideRight"],
        (side) => isOn(properties, side)
      )
      const body = part("m:e")
      const struck: MathNode = isUp || isDown
        ? { _tag: "Enclosed", shape: isUp && isDown ? "cross" : isUp ? "up" : "down", body }
        : body
      return isHidden ? childrenOf(struck) : [{ _tag: "Enclosed", shape: "box", body: struck }]
    }
    case "phant": {
      const show = valueOf(properties, "m:show")
      const isHidden = show === "0" || show === "off" || show === "false"
      return isHidden ? [{ _tag: "Phantom", body: part("m:e") }] : childrenOf(part("m:e"))
    }
    default:
      return removed.has(element.name) || Str.endsWith("Pr")(element.name)
        ? []
        : childrenOf(readChildren(element, depth + 1))
  }
}

const marks: ReadonlyMap<string, string> = new Map([
  ["^", "\u0302"],
  ["ˆ", "\u0302"],
  ["~", "\u0303"],
  ["˜", "\u0303"],
  ["¯", "\u0304"],
  ["‾", "\u0305"],
  ["→", "\u20d7"],
  ["⃑", "\u20d7"],
  ["˙", "\u0307"],
  ["¨", "\u0308"],
  ["ˇ", "\u030c"],
  ["˘", "\u0306"],
  ["´", "\u0301"],
  ["`", "\u0300"],
  ["˚", "\u030a"]
])

const toPlainTag = (nodes: ReadonlyArray<MathNode>): string =>
  Arr.join(
    Arr.map(nodes, (node): string => {
      switch (node._tag) {
        case "Atom":
        case "Text":
        case "Name":
          return node.text === "−" ? "-" : node.text
        case "Space":
          return " "
        case "Fenced":
          return `${node.open}${toPlainTag(Arr.flatMap(node.parts, childrenOf))}${node.close}`
        default:
          return toTex(node)
      }
    }),
    ""
  )

const readChildren = (parent: Xml.Element, depth: number): MathNode =>
  row(withoutTypedSpaces(Arr.flatMap(elements(parent), (node) => readElement(node, depth))))

/** Reads an `m:oMath` as TeX. */
export const ommlToTex = (math: Xml.Element): string => toTex(readChildren(math, 0))

// -- Writing ----------------------------------------------------------------

/** How a run is written: the script and style of its letters, or `text`, which is not part of the math. */
type RunStyle = Variant | "text" | "bold text" | "italic text" | undefined

const runStyles: Readonly<Record<Exclude<RunStyle, undefined>, ReadonlyArray<Xml.Element>>> = {
  normal: [el("m:sty", { "m:val": "p" })],
  italic: [el("m:sty", { "m:val": "i" })],
  bold: [el("m:sty", { "m:val": "b" })],
  "bold-italic": [el("m:sty", { "m:val": "bi" })],
  "double-struck": [el("m:scr", { "m:val": "double-struck" }), el("m:sty", { "m:val": "p" })],
  script: [el("m:scr", { "m:val": "script" }), el("m:sty", { "m:val": "p" })],
  fraktur: [el("m:scr", { "m:val": "fraktur" }), el("m:sty", { "m:val": "p" })],
  sans: [el("m:scr", { "m:val": "sans-serif" }), el("m:sty", { "m:val": "p" })],
  mono: [el("m:scr", { "m:val": "monospace" }), el("m:sty", { "m:val": "p" })],
  text: [el("m:nor")],
  "bold text": [el("m:nor")],
  "italic text": [el("m:nor")]
}

const spaces: ReadonlyArray<readonly [number, string]> = [
  [1, "\u2003"],
  [0.5, "\u2002"],
  [5 / 18, "\u2004"],
  [0.25, "\u00a0"],
  [2 / 9, "\u2005"],
  [1 / 6, "\u2009"]
]

const spaceText = (width: number): string => {
  let left = Math.min(width, 40)
  let out = ""
  for (const [size, character] of spaces) {
    while (left > size - 0.01) {
      out += character
      left -= size
    }
  }
  return out
}

/**
 * Writes TeX as the children of an `m:oMath`. `format` is the formatting of the text around the
 * equation, in the order the schema has it.
 */
export const texToOmml = (tex: string, format: ReadonlyArray<Xml.Element> = []): ReadonlyArray<Xml.Element> => {
  const font = el("w:rFonts", { "w:ascii": "Cambria Math", "w:hAnsi": "Cambria Math" })
  const others = Arr.filter(format, ({ name }) => name !== "w:rFonts" && name !== "w:rStyle")
  const control = el("m:ctrlPr", {}, [el("w:rPr", {}, [font, ...others])])
  const properties = (name: string, children: ReadonlyArray<Xml.Element> = []) => el(name, {}, [...children, control])
  const val = (name: string, value: string) => el(name, { "m:val": value })

  const run = (text: string, style?: RunStyle): Xml.Element => {
    const mark = style === "bold text" ? [el("w:b")] : style === "italic text" ? [el("w:i")] : []
    return el("m:r", {}, [
      ...(style === undefined ? [] : [el("m:rPr", {}, runStyles[style])]),
      el("w:rPr", {}, [
        font,
        ...mark,
        ...Arr.filter(others, ({ name }) => mark.length === 0 || name !== mark[0]!.name)
      ]),
      el("m:t", { "xml:space": "preserve" }, [text])
    ])
  }

  /** The content of an argument. One with nothing in it shows as a box to fill in, unless it has a character without a width. */
  const filled = (nodes: ReadonlyArray<MathNode>): ReadonlyArray<Xml.Element> => {
    const children = write(nodes)
    return children.length === 0 ? [run("\u200b")] : children
  }

  const argument = (name: string, node: MathNode): Xml.Element => el(name, {}, filled(childrenOf(node)))

  const writeScripts = (
    base: Xml.Element,
    sub: MathNode | undefined,
    sup: MathNode | undefined
  ): Xml.Element =>
    sub !== undefined && sup !== undefined
      ? el("m:sSubSup", {}, [properties("m:sSubSupPr"), base, argument("m:sub", sub), argument("m:sup", sup)])
      : sup !== undefined
      ? el("m:sSup", {}, [properties("m:sSupPr"), base, argument("m:sup", sup)])
      : el("m:sSub", {}, [properties("m:sSubPr"), base, argument("m:sub", sub ?? emptyRow)])

  const writeTable = (table: Table): Xml.Element => {
    if (table.kind === "aligned" || table.kind === "gathered") {
      return el("m:eqArr", {}, [
        properties("m:eqArrPr"),
        ...Arr.map(table.rows, (cells) => {
          const children = Arr.flatMap(cells, (cell, index) => [...(index === 0 ? [] : [run("&")]), ...write([cell])])
          return el("m:e", {}, children.length === 0 ? [run("\u200b")] : children)
        })
      ])
    }
    const columns = Arr.reduce(table.rows, 1, (max, cells) => Math.max(max, cells.length))
    const aligns = Arr.makeBy(columns, (index) => table.kind === "cases" ? "left" : table.align?.[index] ?? "center")
    return el("m:m", {}, [
      properties("m:mPr", [
        el(
          "m:mcs",
          {},
          Arr.map(aligns, (align) => el("m:mc", {}, [el("m:mcPr", {}, [val("m:count", "1"), val("m:mcJc", align)])]))
        )
      ]),
      ...Arr.map(
        table.rows,
        (cells) => el("m:mr", {}, Arr.makeBy(columns, (index) => argument("m:e", cells[index] ?? emptyRow)))
      )
    ])
  }

  const limit = (name: "m:limLow" | "m:limUpp", base: Xml.Element, node: MathNode): Xml.Element =>
    el(name, {}, [properties(`${name}Pr`), base, argument("m:lim", node)])

  /** A base with something under it, over it or both. */
  const writeStack = (
    base: ReadonlyArray<Xml.Element>,
    under: MathNode | undefined,
    over: MathNode | undefined
  ): ReadonlyArray<Xml.Element> => {
    const lower = under === undefined ? base : [limit("m:limLow", el("m:e", {}, base), under)]
    return over === undefined ? lower : [limit("m:limUpp", el("m:e", {}, lower), over)]
  }

  const writeNode = (node: Exclude<MathNode, { readonly _tag: "Row" }>): ReadonlyArray<Xml.Element> => {
    switch (node._tag) {
      case "Atom":
        return [run(node.text, shownVariant(node))]
      case "Name":
        return [run(node.text, "normal")]
      case "Text":
        return node.text === "" ? [] : [run(node.text, node.style === undefined ? "text" : `${node.style} text`)]
      case "Raw":
        return [run(node.tex, "text")]
      case "Space": {
        const text = spaceText(node.width)
        return text === "" ? [] : [run(text)]
      }
      case "Fraction":
        return [
          el("m:f", {}, [
            properties("m:fPr", [
              val("m:type", node.line === "none" ? "noBar" : node.line === "slash" ? "skw" : "bar")
            ]),
            argument("m:num", node.numerator),
            argument("m:den", node.denominator)
          ])
        ]
      case "Root":
        return [
          el("m:rad", {}, [
            properties("m:radPr", node.index === undefined ? [val("m:degHide", "1")] : []),
            node.index === undefined ? el("m:deg") : argument("m:deg", node.index),
            argument("m:e", node.body)
          ])
        ]
      case "Scripts":
        return [writeScripts(argument("m:e", node.base), node.sub, node.sup)]
      case "PreScripts":
        return [
          el("m:sPre", {}, [
            properties("m:sPrePr"),
            argument("m:sub", node.sub ?? emptyRow),
            argument("m:sup", node.sup ?? emptyRow),
            argument("m:e", node.base)
          ])
        ]
      case "Stack":
        return writeStack(filled(childrenOf(node.base)), node.under, node.over)
      case "Accent": {
        const isLine = node.mark === "\u0305" || node.mark === "\u0332"
        return [
          isLine
            ? el("m:bar", {}, [
              properties("m:barPr", [val("m:pos", node.mark === "\u0305" ? "top" : "bot")]),
              argument("m:e", node.base)
            ])
            : el("m:acc", {}, [properties("m:accPr", [val("m:chr", node.mark)]), argument("m:e", node.base)])
        ]
      }
      case "Brace": {
        const isOver = node.position === "over"
        const brace = el("m:groupChr", {}, [
          properties("m:groupChrPr", [
            val("m:chr", isOver ? "⏞" : "⏟"),
            val("m:pos", isOver ? "top" : "bot"),
            val("m:vertJc", isOver ? "bot" : "top")
          ]),
          argument("m:e", node.base)
        ])
        return writeStack([brace], isOver ? undefined : node.label, isOver ? node.label : undefined)
      }
      case "Fenced":
        return [
          el("m:d", {}, [
            properties("m:dPr", [
              val("m:begChr", node.open),
              ...(node.parts.length > 1 ? [val("m:sepChr", node.separator)] : []),
              val("m:endChr", node.close)
            ]),
            ...Arr.map(node.parts, (part) => argument("m:e", part))
          ])
        ]
      case "Table":
        return [writeTable(node)]
      case "Enclosed": {
        const strikes = [
          ...(node.shape === "up" || node.shape === "cross" ? [val("m:strikeBLTR", "1")] : []),
          ...(node.shape === "down" || node.shape === "cross" ? [val("m:strikeTLBR", "1")] : [])
        ]
        const sides = node.shape === "box"
          ? []
          : Arr.map(["m:hideTop", "m:hideBot", "m:hideLeft", "m:hideRight"], (side) => val(side, "1"))
        return [
          el("m:borderBox", {}, [properties("m:borderBoxPr", [...sides, ...strikes]), argument("m:e", node.body)])
        ]
      }
      case "Phantom":
        return [el("m:phant", {}, [properties("m:phantPr", [val("m:show", "0")]), argument("m:e", node.body)])]
      case "Tag":
        return [run(node.text, "text")]
    }
  }

  const write = (nodes: ReadonlyArray<MathNode>): ReadonlyArray<Xml.Element> => {
    const items = Arr.flatMap(nodes, childrenOf)
    const out: Array<Xml.Element> = []
    let text = ""
    let style: RunStyle
    const flush = () => {
      if (text !== "") out.push(run(text, style))
      text = ""
    }
    for (let index = 0; index < items.length; index++) {
      const item = items[index]!
      if (item._tag === "Row") continue
      if (item._tag === "Atom" && !isLarge(item)) {
        const next = shownVariant(item)
        if (next !== style) flush()
        style = next
        text += item.text
        continue
      }
      flush()
      style = undefined
      const base = item._tag === "Scripts" ? item.base : item
      if (base._tag !== "Name" && !isLarge(base)) {
        for (const element of writeNode(item)) out.push(element)
        continue
      }
      // What a function or a large operator applies to is inside it
      const length = operandLength(items, index + 1)
      const operand = items.slice(index + 1, index + 1 + length)
      const sub = item._tag === "Scripts" ? item.sub : undefined
      const sup = item._tag === "Scripts" ? item.sup : undefined
      if (isLarge(base)) {
        const isAbove = (item._tag === "Scripts" ? item.limits : undefined) ?? !isIntegral(base)
        out.push(el("m:nary", {}, [
          properties("m:naryPr", [
            val("m:chr", base.text),
            val("m:limLoc", isAbove ? "undOvr" : "subSup"),
            ...(sub === undefined ? [val("m:subHide", "1")] : []),
            ...(sup === undefined ? [val("m:supHide", "1")] : [])
          ]),
          sub === undefined ? el("m:sub") : argument("m:sub", sub),
          sup === undefined ? el("m:sup") : argument("m:sup", sup),
          el("m:e", {}, filled(operand))
        ]))
        index += length
        continue
      }
      const hasLimits = (item._tag === "Scripts" ? item.limits : undefined) ?? base.limits
      const name = run(base.text, "normal")
      const scripted = sub === undefined && sup === undefined
        ? [name]
        : hasLimits
        ? writeStack([name], sub, sup)
        : [writeScripts(el("m:e", {}, [name]), sub, sup)]
      if (length === 0) {
        for (const element of scripted) out.push(element)
      } else {
        out.push(
          el("m:func", {}, [properties("m:funcPr"), el("m:fName", {}, scripted), el("m:e", {}, filled(operand))])
        )
        index += length
      }
    }
    flush()
    return out
  }

  const items = childrenOf(parseTex(tex))
  const tag = Arr.findFirst(items, (item) => item._tag === "Tag")
  if (Option.isNone(tag) || tag.value._tag !== "Tag") return write(items)
  const body = Arr.filter(items, (item) => item._tag !== "Tag")
  return [
    el("m:eqArr", {}, [
      properties("m:eqArrPr", [val("m:maxDist", "1")]),
      el("m:e", {}, [...write(body), run("#"), run(tag.value.text, "text")])
    ])
  ]
}
