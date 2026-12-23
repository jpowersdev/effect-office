import * as Arr from "effect/Array"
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
  namedCharacter,
  operandLength,
  parseTex,
  plainLetters,
  readCharacters,
  replaceEach,
  row,
  shownVariant,
  styledText,
  type Table,
  toTex,
  type Variant
} from "./math.ts"
import { el, type Node } from "./xml.ts"

// Equations in web pages, EPUB books and OpenDocument formulas (MathML).

export const mathmlNamespace = "http://www.w3.org/1998/Math/MathML"

// -- Reading ----------------------------------------------------------------

/** An element of MathML, whichever parser read it. */
export interface MathmlElement {
  readonly name: string
  readonly attributes: Readonly<Record<string, string>>
  readonly children: ReadonlyArray<MathmlElement | string>
}

const localName = (element: MathmlElement): string => Str.toLowerCase(Str.replace(/^.*:/, "")(element.name))

const elementsOf = (element: MathmlElement): ReadonlyArray<MathmlElement> =>
  Arr.filter(element.children, (node): node is MathmlElement => typeof node !== "string")

/** Entities of MathML that TeX has no command of the same name for. */
const entities: Readonly<Record<string, string>> = {
  minus: "−",
  sdot: "⋅",
  middot: "⋅",
  infin: "∞",
  radic: "√",
  part: "∂",
  rarr: "→",
  larr: "←",
  harr: "↔",
  rArr: "⇒",
  hArr: "⇔",
  isin: "∈",
  notin: "∉",
  sub: "⊂",
  sup: "⊃",
  sube: "⊆",
  supe: "⊇",
  empty: "∅",
  exist: "∃",
  and: "∧",
  or: "∨",
  thinsp: "\u2009",
  ThickSpace: "\u2005",
  InvisibleTimes: "",
  it: "",
  ApplyFunction: "",
  af: "",
  DifferentialD: "d",
  dd: "d",
  ExponentialE: "e",
  ee: "e"
}

const rawText = (element: MathmlElement, depth = 0): string =>
  depth > maxDepth
    ? ""
    : Arr.join(
      Arr.map(element.children, (node) => typeof node === "string" ? node : rawText(node, depth + 1)),
      ""
    )

/** The text of an element. A parser of HTML leaves the entities it does not know as they are. */
const textOf = (element: MathmlElement): string =>
  replaceEach(
    /&([a-zA-Z]+);/g,
    ([match, name = ""]) => entities[name] ?? namedCharacter(name) ?? match
  )(rawText(element))

const tokenText = (element: MathmlElement): string => Str.trim(Str.replace(/[ \t\r\n]+/g, " ")(textOf(element)))

const variants: Readonly<Record<string, Variant>> = {
  normal: "normal",
  italic: "italic",
  bold: "bold",
  "bold-italic": "bold-italic",
  "double-struck": "double-struck",
  script: "script",
  "bold-script": "script",
  fraktur: "fraktur",
  "bold-fraktur": "fraktur",
  "sans-serif": "sans",
  "bold-sans-serif": "sans",
  "sans-serif-italic": "sans",
  "sans-serif-bold-italic": "sans",
  monospace: "mono"
}

const overMarks: ReadonlyMap<string, string> = new Map([
  ["^", "\u0302"],
  ["ˆ", "\u0302"],
  ["~", "\u0303"],
  ["˜", "\u0303"],
  ["¯", "\u0304"],
  ["‾", "\u0305"],
  ["_", "\u0305"],
  ["→", "\u20d7"],
  ["⃗", "\u20d7"],
  ["←", "\u20d6"],
  ["↔", "\u20e1"],
  ["˙", "\u0307"],
  [".", "\u0307"],
  ["¨", "\u0308"],
  ["⃛", "\u20db"],
  ["ˇ", "\u030c"],
  ["˘", "\u0306"],
  ["´", "\u0301"],
  ["`", "\u0300"],
  ["˚", "\u030a"]
])

const lengthInEms = (value: string | undefined): number => {
  const match = /^\s*(-?[\d.]+)\s*(em|ex|px|pt|mu|cm|mm|in)?/.exec(value ?? "")
  const unit = { em: 1, ex: 0.43, px: 0.0625, pt: 0.083, mu: 1 / 18, cm: 2.36, mm: 0.236, in: 6 }
  const width = (Number(match?.[1] ?? 0) || 0) * unit[(match?.[2] ?? "em") as keyof typeof unit]
  const named = /^(?:(negative)?(veryverythin|verythin|thin|medium|thick|verythick|veryverythick)mathspace)$/.exec(
    value ?? ""
  )
  if (named === null) return width
  const size = Arr.findFirstIndex(
    ["veryverythin", "verythin", "thin", "medium", "thick", "verythick", "veryverythick"],
    (name) => name === named[2]
  )
  return (Option.getOrElse(size, () => 0) + 1) / 18 * (named[1] === undefined ? 1 : -1)
}

const isFence = (element: MathmlElement | undefined, form: "prefix" | "postfix"): boolean =>
  element !== undefined && localName(element) === "mo" && element.attributes.fence !== "false" &&
  (form === "prefix" ? /^[([{⟨⌊⌈|‖⟮⟦]$/ : /^[)\]}⟩⌋⌉|‖⟯⟧]$/).test(tokenText(element))

const readRow = (elements: ReadonlyArray<MathmlElement>, depth: number): MathNode =>
  row(Arr.flatMap(elements, (element) => childrenOf(readElement(element, depth))))

const readTable = (element: MathmlElement, depth: number): Table => {
  const lines = Arr.filter(elementsOf(element), (line) => /^m(?:labeled)?tr$/.test(localName(line)))
  const rows = Arr.map(lines, (line) => {
    const cells = Arr.filter(elementsOf(line), (cell) => localName(cell) === "mtd")
    return Arr.map(
      localName(line) === "mlabeledtr" ? Arr.drop(cells, 1) : cells,
      (cell) => readRow(elementsOf(cell), depth)
    )
  })
  // On the table, or on its cells
  const ofCell = (cell: MathmlElement): string =>
    cell.attributes.columnalign ?? /text-align\s*:\s*(\w+)/.exec(cell.attributes.style ?? "")?.[1] ?? "center"
  const given = element.attributes.columnalign === undefined
    ? Arr.map(lines[0] === undefined ? [] : elementsOf(lines[0]), ofCell)
    : Arr.filter(Str.split(/\s+/)(element.attributes.columnalign), Str.isNonEmpty)
  const columns = Arr.reduce(rows, 0, (max, cells) => Math.max(max, cells.length))
  const align = Arr.map(Arr.range(1, Math.max(1, columns)), (_, index) => {
    const name = given[Math.min(index, given.length - 1)]
    return name === "left" || name === "right" ? name : "center" as const
  })
  const isAligned = columns > 1 && Arr.every(align, (name, index) => name === (index % 2 === 0 ? "right" : "left"))
  return {
    _tag: "Table",
    kind: isAligned ? "aligned" : "matrix",
    rows,
    ...(isAligned || Arr.every(align, (name) => name === "center") ? {} : { align })
  }
}

const readElement = (element: MathmlElement, depth: number): MathNode => {
  if (depth > maxDepth) return { _tag: "Text", text: tokenText(element) }
  const children = elementsOf(element)
  const read = (child: MathmlElement | undefined): MathNode =>
    child === undefined || localName(child) === "none" || localName(child) === "mprescripts"
      ? emptyRow
      : readElement(child, depth + 1)
  const part = (index: number): MathNode => read(children[index])
  const all = (): MathNode => readRow(children, depth + 1)
  const variant = variants[element.attributes.mathvariant ?? ""]
  const name = localName(element)
  switch (name) {
    case "mi": {
      const text = tokenText(element)
      if (isFunctionName(text)) return functionName(text)
      const count = Arr.fromIterable(text).length
      if (count > 1 && /^[a-zA-Z][a-zA-Z0-9 ]*$/.test(text) && (variant === undefined || variant === "normal")) {
        return { _tag: "Name", text, limits: false }
      }
      return row(readCharacters(text, variant ?? (count > 1 ? "normal" : undefined)))
    }
    case "mn":
      return row(readCharacters(tokenText(element), variant))
    case "mo": {
      const text = tokenText(element)
      return isFunctionName(text)
        ? functionName(text)
        : /^[a-zA-Z]{2,}$/.test(text)
        ? { _tag: "Name", text, limits: element.attributes.movablelimits === "true" }
        : row(readCharacters(text === "|" && element.attributes.stretchy === "false" ? "|" : text, variant))
    }
    case "mtext": {
      const text = plainLetters(Str.replace(/[ \t\r\n\u00a0]+/g, " ")(textOf(element)))
      return text === ""
        ? emptyRow
        : {
          _tag: "Text",
          text,
          ...(variant === "bold" || variant === "italic" ? { style: variant } : {})
        }
    }
    case "ms":
      return { _tag: "Text", text: `"${tokenText(element)}"` }
    case "mspace": {
      const width = lengthInEms(element.attributes.width)
      return width === 0 ? emptyRow : { _tag: "Space", width }
    }
    case "mfrac": {
      const isBare = /^0(?:\.0*)?(?:[a-z%]+)?$/.test(Str.trim(element.attributes.linethickness ?? ""))
      return {
        _tag: "Fraction",
        numerator: part(0),
        denominator: part(1),
        line: isBare ? "none" : element.attributes.bevelled === "true" ? "slash" : "bar"
      }
    }
    case "msqrt":
      return { _tag: "Root", body: all() }
    case "mroot":
      return { _tag: "Root", body: part(0), index: part(1) }
    case "msub":
      return { _tag: "Scripts", base: part(0), sub: part(1) }
    case "msup":
      return { _tag: "Scripts", base: part(0), sup: part(1) }
    case "msubsup":
      return { _tag: "Scripts", base: part(0), sub: part(1), sup: part(2) }
    case "munder":
      return readLimits(part(0), children[1], undefined, read)
    case "mover":
      return readLimits(part(0), undefined, children[1], read)
    case "munderover":
      return readLimits(part(0), children[1], children[2], read)
    case "mmultiscripts": {
      const at = Option.getOrElse(
        Arr.findFirstIndex(children, (child) => localName(child) === "mprescripts"),
        () => children.length
      )
      const join = (from: number, to: number): MathNode =>
        row(
          Arr.flatMap(
            children,
            (child, index) => index >= from && index < to && (index - from) % 2 === 0 ? childrenOf(read(child)) : []
          )
        )
      const optional = (key: "sub" | "sup", node: MathNode) => isEmpty(node) ? {} : { [key]: node }
      const after = { ...optional("sub", join(1, at)), ...optional("sup", join(2, at)) }
      const before = {
        ...optional("sub", join(at + 1, children.length)),
        ...optional("sup", join(at + 2, children.length))
      }
      const base: MathNode = "sub" in after || "sup" in after ? { _tag: "Scripts", base: part(0), ...after } : part(0)
      return "sub" in before || "sup" in before ? { _tag: "PreScripts", base, ...before } : base
    }
    case "mtable":
      return readTable(element, depth + 1)
    case "mfenced": {
      const separators = Str.replace(/\s+/g, "")(element.attributes.separators ?? ",")
      return {
        _tag: "Fenced",
        open: Str.trim(element.attributes.open ?? "("),
        close: Str.trim(element.attributes.close ?? ")"),
        separator: children.length > 1 ? Str.slice(0, 1)(separators) : "",
        parts: children.length === 0 ? [emptyRow] : Arr.map(children, read)
      }
    }
    case "menclose": {
      const notation = Str.split(/\s+/)(element.attributes.notation ?? "")
      const isUp = Arr.contains(notation, "updiagonalstrike")
      const isDown = Arr.contains(notation, "downdiagonalstrike")
      if (Arr.contains(notation, "radical")) return { _tag: "Root", body: all() }
      if (Arr.contains(notation, "top")) return { _tag: "Accent", base: all(), mark: "\u0305" }
      if (Arr.contains(notation, "bottom")) return { _tag: "Accent", base: all(), mark: "\u0332" }
      return isUp || isDown
        ? { _tag: "Enclosed", shape: isUp && isDown ? "cross" : isUp ? "up" : "down", body: all() }
        : Arr.contains(notation, "box") || Arr.contains(notation, "roundedbox")
        ? { _tag: "Enclosed", shape: "box", body: all() }
        : all()
    }
    case "mphantom":
      return { _tag: "Phantom", body: all() }
    case "semantics":
    case "maction":
      return part(0)
    case "annotation":
    case "annotation-xml":
      return emptyRow
    default: {
      // Brackets around a row stretch to its height
      if (children.length < 2 || !isFence(children[0], "prefix")) return all()
      const last = children[children.length - 1]
      const isClosed = isFence(last, "postfix")
      const inner = readRow(isClosed ? children.slice(1, -1) : Arr.drop(children, 1), depth + 1)
      const isCases = !isClosed && inner._tag === "Table" && tokenText(children[0]!) === "{"
      if (!isClosed && !isCases) return all()
      return {
        _tag: "Fenced",
        open: tokenText(children[0]!),
        close: isClosed ? tokenText(last!) : "",
        separator: "",
        parts: [isCases ? { _tag: "Table", kind: "cases", rows: inner.rows } : inner]
      }
    }
  }
}

/** What is under and over a base: the limits of a sum, a mark, a brace or anything else. */
const readLimits = (
  base: MathNode,
  under: MathmlElement | undefined,
  over: MathmlElement | undefined,
  read: (element: MathmlElement | undefined) => MathNode
): MathNode => {
  const sign = (element: MathmlElement | undefined): string =>
    element === undefined || localName(element) !== "mo" ? "" : tokenText(element)
  if (under === undefined && over !== undefined) {
    if (sign(over) === "⏞") return { _tag: "Brace", base, position: "over" }
    const mark = overMarks.get(sign(over)) ?? (/^\p{Mn}$/u.test(sign(over)) ? sign(over) : undefined)
    if (mark !== undefined) {
      const isWide = mark === "\u0304" && !(base._tag === "Atom" && base.text.length === 1)
      return { _tag: "Accent", base, mark: isWide ? "\u0305" : mark }
    }
  }
  if (over === undefined && under !== undefined) {
    if (sign(under) === "⏟") return { _tag: "Brace", base, position: "under" }
    if (Arr.contains(["_", "\u0332", "‾", "¯"], sign(under))) return { _tag: "Accent", base, mark: "\u0332" }
  }
  if (base._tag === "Brace" && base.label === undefined) {
    if (base.position === "over" && under === undefined) return { ...base, label: read(over) }
    if (base.position === "under" && over === undefined) return { ...base, label: read(under) }
  }
  const parts = (first: "sub" | "under", second: "sup" | "over") => ({
    ...(under === undefined ? {} : { [first]: read(under) }),
    ...(over === undefined ? {} : { [second]: read(over) })
  })
  if (isLarge(base) || base._tag === "Name") {
    return {
      _tag: "Scripts",
      base: base._tag === "Name" ? { ...base, limits: true } : base,
      ...parts("sub", "sup"),
      ...(isLarge(base) && isIntegral(base) ? { limits: true } : {})
    }
  }
  return { _tag: "Stack", base, ...parts("under", "over") }
}

const findTex = (element: MathmlElement, depth: number): string | undefined => {
  for (const child of depth > maxDepth ? [] : elementsOf(element)) {
    if (localName(child) === "annotation") {
      if (
        /^(?:application\/x-tex|application\/x-latex|TeX|LaTeX|text\/x-latex)$/i.test(child.attributes.encoding ?? "")
      ) {
        const tex = Str.trim(textOf(child))
        if (tex !== "") return tex
      }
    } else if (/^(?:semantics|mrow|mstyle)$/.test(localName(child))) {
      const tex = findTex(child, depth + 1)
      if (tex !== undefined) return tex
    }
  }
  return undefined
}

/** Reads a `math` element as TeX: the TeX that it was made from when it has that, or else what it shows. */
export const mathmlToTex = (math: MathmlElement): string => findTex(math, 0) ?? toTex(readRow(elementsOf(math), 0))

export const isDisplayMath = (math: MathmlElement): boolean =>
  Str.toLowerCase(math.attributes.display ?? "") === "block" || math.attributes.mode === "display"

// -- Writing ----------------------------------------------------------------

const markSigns: ReadonlyMap<string, string> = new Map([
  ["\u0302", "^"],
  ["\u0303", "~"],
  ["\u0304", "¯"],
  ["\u0305", "‾"],
  ["\u20d7", "→"],
  ["\u20d6", "←"],
  ["\u20e1", "↔"],
  ["\u0307", "˙"],
  ["\u0308", "¨"],
  ["\u20db", "⃛"],
  ["\u030c", "ˇ"],
  ["\u0306", "˘"],
  ["\u0301", "´"],
  ["\u0300", "`"],
  ["\u030a", "˚"]
])

const leaf = (name: string, text: string, attributes: Readonly<Record<string, string>> = {}): Node =>
  el(name, attributes, [text])

const only = (nodes: ReadonlyArray<Node>): Node => nodes.length === 1 ? nodes[0]! : el("mrow", {}, nodes)

const writeAtom = (atom: Atom): Node => {
  if (atom.kind === "number") return leaf("mn", styledText(atom))
  if (atom.kind === "operator") {
    // Brackets that were not asked to grow stay the size of the text
    const isBracket = /^[()[\]{}|‖⟨⟩⌊⌋⌈⌉⟮⟯⟦⟧]$/.test(atom.text)
    return leaf("mo", atom.text, {
      ...(isBracket ? { stretchy: "false" } : {}),
      // A line can be on either side, so it has space on both unless told otherwise
      ...(atom.text === "|" || atom.text === "‖" ? { lspace: "0", rspace: "0" } : {})
    })
  }
  return leaf("mi", styledText(atom), shownVariant(atom) === "normal" ? { mathvariant: "normal" } : {})
}

const fence = (text: string, form: "prefix" | "postfix" | "infix"): ReadonlyArray<Node> =>
  text === "" ? [] : [leaf("mo", text, { form, fence: "true", stretchy: "true" })]

const writeTable = (table: Table): Node => {
  const columns = Arr.reduce(table.rows, 1, (max, cells) => Math.max(max, cells.length))
  const aligns = Arr.makeBy(columns, (index): string =>
    table.kind === "aligned"
      ? index % 2 === 0 ? "right" : "left"
      : table.kind === "cases"
      ? "left"
      : table.align?.[index] ?? "center")
  const isPlain = Arr.every(aligns, (align) => align === "center")
  // Browsers follow the style, and other readers the attribute
  return el(
    "mtable",
    {
      ...(isPlain ? {} : { columnalign: Arr.join(aligns, " ") }),
      ...(table.kind === "aligned" ? { displaystyle: "true", columnspacing: "0em" } : {})
    },
    Arr.map(table.rows, (cells) =>
      el(
        "mtr",
        {},
        Arr.map(
          cells,
          (cell, index) =>
            table.kind === "aligned"
              ? el(
                "mtd",
                { style: `text-align:${aligns[index]};padding-left:0;padding-right:0` },
                // After something empty, an operator has the space around it that it has between two values
                index % 2 === 0 ? writeRow(cell) : [el("mrow"), ...writeRow(cell)]
              )
              : el("mtd", isPlain ? {} : { style: `text-align:${aligns[index]}` }, writeRow(cell))
        )
      ))
  )
}

const writeNode = (node: MathNode): Node => {
  const one = (child: MathNode | undefined): Node => only(child === undefined ? [] : writeRow(child))
  switch (node._tag) {
    case "Row":
      return only(writeRow(node))
    case "Atom":
      return writeAtom(node)
    case "Name":
      return node.limits ? leaf("mo", node.text, { movablelimits: "true" }) : leaf("mi", node.text)
    case "Text":
      // Spaces at the ends do not show unless they are of the kind that does not break
      return leaf(
        "mtext",
        Str.replace(/^\s+|\s+$/g, "\u00a0")(node.text),
        node.style === undefined ? {} : { mathvariant: node.style }
      )
    case "Raw":
      return leaf("mtext", node.tex)
    case "Space":
      return el("mspace", { width: `${Num.round(node.width, 4)}em` })
    case "Fraction":
      return el(
        "mfrac",
        node.line === "none" ? { linethickness: "0" } : node.line === "slash" ? { bevelled: "true" } : {},
        [one(node.numerator), one(node.denominator)]
      )
    case "Root":
      return node.index === undefined
        ? el("msqrt", {}, writeRow(node.body))
        : el("mroot", {}, [one(node.body), one(node.index)])
    case "Scripts": {
      const { base, sub, sup } = node
      const usual = isLarge(base) ? !isIntegral(base) : base._tag === "Name" && base.limits
      const isAbove = node.limits ?? usual
      const name = sub !== undefined && sup !== undefined
        ? isAbove ? "munderover" : "msubsup"
        : sub !== undefined
        ? isAbove ? "munder" : "msub"
        : isAbove
        ? "mover"
        : "msup"
      return el(name, {}, [
        one(base),
        ...(sub === undefined ? [] : [one(sub)]),
        ...(sup === undefined ? [] : [one(sup)])
      ])
    }
    case "PreScripts":
      return el("mmultiscripts", {}, [one(node.base), el("mprescripts"), one(node.sub), one(node.sup)])
    case "Stack":
      return node.under !== undefined && node.over !== undefined
        ? el("munderover", {}, [one(node.base), one(node.under), one(node.over)])
        : el(node.over === undefined ? "munder" : "mover", {}, [one(node.base), one(node.over ?? node.under)])
    case "Accent":
      return node.mark === "\u0332"
        ? el("munder", { accentunder: "true" }, [one(node.base), leaf("mo", "_", { stretchy: "true" })])
        : el("mover", { accent: "true" }, [
          one(node.base),
          leaf("mo", markSigns.get(node.mark) ?? node.mark, {
            stretchy: node.base._tag === "Atom" ? "false" : "true"
          })
        ])
    case "Brace": {
      const isOver = node.position === "over"
      const name = isOver ? "mover" : "munder"
      const braced = el(name, {}, [one(node.base), leaf("mo", isOver ? "⏞" : "⏟", { stretchy: "true" })])
      return node.label === undefined ? braced : el(name, {}, [braced, one(node.label)])
    }
    case "Fenced":
      return el("mrow", {}, [
        ...fence(node.open, "prefix"),
        ...Arr.flatMap(node.parts, (part, index) => [
          ...(index === 0 || node.separator === ""
            ? []
            : /^[,;]$/.test(node.separator)
            ? [leaf("mo", node.separator)]
            : fence(node.separator, "infix")),
          ...writeRow(part)
        ]),
        ...fence(node.close, "postfix")
      ])
    case "Table":
      return writeTable(node)
    case "Enclosed": {
      const notation = {
        box: "box",
        up: "updiagonalstrike",
        down: "downdiagonalstrike",
        cross: "updiagonalstrike downdiagonalstrike"
      }[node.shape]
      return el("menclose", {
        notation,
        // Browsers do not draw `menclose`, but follow its style
        ...(node.shape === "box" ? { style: "border:1px solid;padding:0.2em" } : {})
      }, writeRow(node.body))
    }
    case "Phantom":
      return el("mphantom", {}, writeRow(node.body))
    case "Tag":
      return leaf("mtext", `\u2003${node.text}`)
  }
}

const writeRow = (node: MathNode): ReadonlyArray<Node> => {
  const items = childrenOf(node)
  return Arr.flatMap(items, (item, index) => {
    const base = item._tag === "Scripts" ? item.base : item
    const written = writeNode(item)
    // Says that the name applies to what comes after it, which also puts a space between them
    return base._tag === "Name" && !base.limits && operandLength(items, index + 1) > 0 &&
        !isOperator(items[index + 1], "(")
      ? [written, leaf("mo", "\u2061")]
      : [written]
  })
}

/** Writes TeX as a `math` element, which keeps the TeX it was made from. */
export const texToMathml = (tex: string, display: boolean) =>
  el("math", { xmlns: mathmlNamespace, ...(display ? { display: "block" } : {}) }, [
    el("semantics", {}, [
      el("mrow", {}, writeRow(parseTex(tex))),
      el("annotation", { encoding: "application/x-tex" }, [tex])
    ])
  ])
