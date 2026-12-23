import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"

// Equations. Documents hold them as TeX, which is what Markdown has and people can read and
// write. Each format is read into the tree here and written from it, so that one that changes
// format goes through TeX without losing its structure.

export type Variant =
  | "normal"
  | "italic"
  | "bold"
  | "bold-italic"
  | "double-struck"
  | "script"
  | "fraktur"
  | "sans"
  | "mono"

/** Replaces each match with what a function gives for it and its groups. */
export const replaceEach =
  (
    pattern: RegExp,
    replace: (match: RegExpMatchArray) => string
  ) =>
  (text: string): string => {
    let out = ""
    let last = 0
    for (const match of Str.matchAll(pattern)(text)) {
      const at = match.index ?? 0
      out += `${Str.slice(last, at)(text)}${replace(match)}`
      last = at + match[0].length
    }
    return `${out}${Str.slice(last)(text)}`
  }

/** A letter, a number or an operator. A letter without a `variant` is italic, as is usual in equations. */
export interface Atom {
  readonly _tag: "Atom"
  readonly kind: "letter" | "number" | "operator"
  readonly text: string
  readonly variant?: Variant | undefined
}

/** The name of a function, such as `sin` or `lim`. */
export interface Name {
  readonly _tag: "Name"
  readonly text: string
  /** Whether scripts go above and below in place of beside it, as they do for `lim`. */
  readonly limits: boolean
}

export interface Table {
  readonly _tag: "Table"
  /** `aligned` lines up at every other cell, and `gathered` has lines of one cell. */
  readonly kind: "matrix" | "cases" | "aligned" | "gathered"
  readonly rows: ReadonlyArray<ReadonlyArray<MathNode>>
  readonly align?: ReadonlyArray<"left" | "center" | "right"> | undefined
}

export type MathNode =
  | { readonly _tag: "Row"; readonly children: ReadonlyArray<MathNode> }
  | Atom
  | Name
  | { readonly _tag: "Text"; readonly text: string; readonly style?: "bold" | "italic" | undefined }
  /** A space, with its width in ems. */
  | { readonly _tag: "Space"; readonly width: number }
  /** TeX that is not understood, kept as it is. */
  | { readonly _tag: "Raw"; readonly tex: string }
  | {
    readonly _tag: "Fraction"
    readonly numerator: MathNode
    readonly denominator: MathNode
    readonly line: "bar" | "none" | "slash"
  }
  | { readonly _tag: "Root"; readonly body: MathNode; readonly index?: MathNode | undefined }
  | {
    readonly _tag: "Scripts"
    readonly base: MathNode
    readonly sub?: MathNode | undefined
    readonly sup?: MathNode | undefined
    /** Whether the scripts go above and below the base. Left out, it is as usual for the base. */
    readonly limits?: boolean | undefined
  }
  /** Scripts before their base. */
  | {
    readonly _tag: "PreScripts"
    readonly base: MathNode
    readonly sub?: MathNode | undefined
    readonly sup?: MathNode | undefined
  }
  | {
    readonly _tag: "Stack"
    readonly base: MathNode
    readonly over?: MathNode | undefined
    readonly under?: MathNode | undefined
  }
  /** A mark over a base, given as its combining character. U+0332 is a line under it. */
  | { readonly _tag: "Accent"; readonly base: MathNode; readonly mark: string }
  | {
    readonly _tag: "Brace"
    readonly base: MathNode
    readonly position: "over" | "under"
    readonly label?: MathNode | undefined
  }
  | {
    readonly _tag: "Fenced"
    readonly open: string
    readonly close: string
    readonly separator: string
    readonly parts: ReadonlyArray<MathNode>
  }
  | Table
  | { readonly _tag: "Enclosed"; readonly shape: "box" | "up" | "down" | "cross"; readonly body: MathNode }
  | { readonly _tag: "Phantom"; readonly body: MathNode }
  /** The number of an equation. */
  | { readonly _tag: "Tag"; readonly text: string }

export const maxDepth = 100

export const emptyRow: MathNode = { _tag: "Row", children: [] }

/** Nodes one after another, without rows inside rows. */
export const row = (nodes: ReadonlyArray<MathNode>): MathNode => {
  const children = Arr.flatMap(nodes, (node) => node._tag === "Row" ? node.children : [node])
  return children.length === 1 ? children[0]! : { _tag: "Row", children }
}

export const childrenOf = (node: MathNode): ReadonlyArray<MathNode> => node._tag === "Row" ? node.children : [node]

export const isEmpty = (node: MathNode): boolean => node._tag === "Row" && node.children.length === 0

const operator = (text: string): Atom => ({ _tag: "Atom", kind: "operator", text })

export const isOperator = (node: MathNode | undefined, ...texts: ReadonlyArray<string>): node is Atom =>
  node?._tag === "Atom" && node.kind === "operator" && Arr.contains(texts, node.text)

// -- Characters -------------------------------------------------------------

/** TeX names and their characters. A character with several names is written with the first. */
const names = (list: string): ReadonlyArray<readonly [string, string]> =>
  Arr.map(Str.split(/\s+/)(Str.trim(list)), (entry) => {
    const at = Option.getOrElse(Str.indexOf(":")(entry), () => 0)
    return [Str.slice(0, at)(entry), Str.slice(at + 1)(entry)] as const
  })

const letterNames = names(`
  alpha:α beta:β gamma:γ delta:δ epsilon:ϵ varepsilon:ε zeta:ζ eta:η theta:θ vartheta:ϑ iota:ι kappa:κ
  varkappa:ϰ lambda:λ mu:μ nu:ν xi:ξ omicron:ο pi:π varpi:ϖ rho:ρ varrho:ϱ sigma:σ varsigma:ς tau:τ
  upsilon:υ phi:ϕ varphi:φ chi:χ psi:ψ omega:ω digamma:ϝ
  Gamma:Γ Delta:Δ Theta:Θ Lambda:Λ Xi:Ξ Pi:Π Sigma:Σ Upsilon:Υ Phi:Φ Psi:Ψ Omega:Ω
  ell:ℓ hbar:ℏ hslash:ℏ imath:ı jmath:ȷ wp:℘ Re:ℜ Im:ℑ aleph:ℵ beth:ℶ gimel:ℷ daleth:ℸ
  infty:∞ emptyset:∅ varnothing:∅ partial:∂ nabla:∇ degree:°
`)

const relationNames = names(`
  leq:≤ le:≤ geq:≥ ge:≥ neq:≠ ne:≠ equiv:≡ approx:≈ cong:≅ sim:∼ simeq:≃ asymp:≍ propto:∝ varpropto:∝ doteq:≐
  ll:≪ gg:≫ lll:⋘ ggg:⋙ prec:≺ succ:≻ preceq:⪯ succeq:⪰ leqslant:⩽ geqslant:⩾ lesssim:≲ gtrsim:≳
  lessgtr:≶ gtrless:≷ triangleq:≜ coloneqq:≔ eqqcolon:≕ nleq:≰ ngeq:≱ nless:≮ ngtr:≯
  in:∈ notin:∉ ni:∋ subset:⊂ supset:⊃ subseteq:⊆ supseteq:⊇ subsetneq:⊊ supsetneq:⊋ nsubseteq:⊈ nsupseteq:⊉
  sqsubseteq:⊑ sqsupseteq:⊒ sqsubset:⊏ sqsupset:⊐
  mid:∣ nmid:∤ parallel:∥ nparallel:∦ perp:⊥ vdash:⊢ dashv:⊣ models:⊨ vDash:⊨ Vdash:⊩ bowtie:⋈ therefore:∴ because:∵
  to:→ rightarrow:→ gets:← leftarrow:← leftrightarrow:↔ Rightarrow:⇒ Leftarrow:⇐ Leftrightarrow:⇔
  implies:⟹ Longrightarrow:⟹ impliedby:⟸ Longleftarrow:⟸ iff:⟺ Longleftrightarrow:⟺
  longrightarrow:⟶ longleftarrow:⟵ longleftrightarrow:⟷ mapsto:↦ longmapsto:⟼ hookrightarrow:↪ hookleftarrow:↩
  uparrow:↑ downarrow:↓ updownarrow:↕ Uparrow:⇑ Downarrow:⇓ Updownarrow:⇕ nearrow:↗ searrow:↘ swarrow:↙ nwarrow:↖
  rightharpoonup:⇀ rightharpoondown:⇁ leftharpoonup:↼ leftharpoondown:↽ rightleftharpoons:⇌ leftrightharpoons:⇋
  rightleftarrows:⇄ leftrightarrows:⇆ rightrightarrows:⇉ twoheadrightarrow:↠ rightsquigarrow:⇝ leadsto:⇝
  nrightarrow:↛ nleftarrow:↚ nRightarrow:⇏ nLeftarrow:⇍ nLeftrightarrow:⇎
`)

const binaryNames = names(`
  pm:± mp:∓ times:× div:÷ cdot:⋅ ast:∗ star:⋆ circ:∘ bullet:∙ cup:∪ cap:∩ setminus:∖ smallsetminus:∖
  wedge:∧ land:∧ vee:∨ lor:∨ oplus:⊕ ominus:⊖ otimes:⊗ oslash:⊘ odot:⊙ uplus:⊎ sqcup:⊔ sqcap:⊓
  dagger:† ddagger:‡ amalg:⨿ diamond:⋄ triangleleft:◁ triangleright:▷ ltimes:⋉ rtimes:⋊ boxplus:⊞ boxminus:⊟
  boxtimes:⊠ boxdot:⊡ curlywedge:⋏ curlyvee:⋎ barwedge:⊼ veebar:⊻
`)

const largeNames = names(`
  sum:∑ prod:∏ coprod:∐ int:∫ iint:∬ iiint:∭ iiiint:⨌ oint:∮ oiint:∯ oiiint:∰ bigcup:⋃ bigcap:⋂ bigvee:⋁ bigwedge:⋀
  bigoplus:⨁ bigotimes:⨂ bigodot:⨀ biguplus:⨄ bigsqcup:⨆
`)

const openNames = names(`langle:⟨ lfloor:⌊ lceil:⌈ lbrace:{ lbrack:[ lvert:| lVert:‖ lgroup:⟮ llbracket:⟦ ulcorner:⌜`)
const closeNames = names(`rangle:⟩ rfloor:⌋ rceil:⌉ rbrace:} rbrack:] rvert:| rVert:‖ rgroup:⟯ rrbracket:⟧ urcorner:⌝`)

const otherNames = names(`
  ldots:… dots:… dotsc:… dotsb:⋯ cdots:⋯ vdots:⋮ ddots:⋱ iddots:⋰ prime:′ backprime:‵ forall:∀ exists:∃ nexists:∄
  neg:¬ lnot:¬ top:⊤ bot:⊥ angle:∠ measuredangle:∡ sphericalangle:∢ triangle:△ square:□ Box:□ blacksquare:■
  lozenge:◊ bigstar:★ clubsuit:♣ diamondsuit:♢ heartsuit:♡ spadesuit:♠ flat:♭ natural:♮ sharp:♯ checkmark:✓
  complement:∁ surd:√ S:§ P:¶ copyright:© pounds:£ backslash:\\ vert:| Vert:‖ colon:: lt:< gt:> dag:† ddag:‡
`)

const characters = (list: ReadonlyArray<readonly [string, string]>): ReadonlyArray<string> =>
  Arr.map(list, ([, character]) => character)

const relations = new Set([...characters(relationNames), "=", "<", ">", ":"])
const binaries = new Set([...characters(binaryNames), "+", "−", "/"])
const larges = new Set(characters(largeNames))
const integrals = new Set(["∫", "∬", "∭", "⨌", "∮", "∯", "∰"])
const letters = new Set(characters(letterNames))
const pairs: ReadonlyMap<string, string> = new Map([
  ["(", ")"],
  ["[", "]"],
  ["{", "}"],
  ["⟨", "⟩"],
  ["⌊", "⌋"],
  ["⌈", "⌉"],
  ["⟮", "⟯"],
  ["⟦", "⟧"],
  ["⌜", "⌝"]
])
const closers = new Set(pairs.values())

/** Whether a node is an operator that is written large, such as a sum or an integral. */
export const isLarge = (node: MathNode): node is Atom & { readonly kind: "operator" } =>
  node._tag === "Atom" && larges.has(node.text)

export const isIntegral = (node: Atom): boolean => integrals.has(node.text)

const isAt = (node: MathNode | undefined, set: ReadonlySet<string>): boolean =>
  node?._tag === "Atom" && node.kind === "operator" && set.has(node.text)

const allNames = [
  ...letterNames,
  ...relationNames,
  ...binaryNames,
  ...largeNames,
  ...openNames,
  ...closeNames,
  ...otherNames
]
const characterOf: ReadonlyMap<string, string> = new Map(allNames)
const nameOf: ReadonlyMap<string, string> = new Map([
  ...Arr.flatMap(Arr.reverse(allNames), ([name, character]) => character > "~" ? [[character, name] as const] : []),
  ["\\", "backslash"],
  ["‖", "|"]
])

const functionNames = new Set(
  Str.split(" ")(
    "arccos arcsin arctan arg cos cosh cot coth csc deg dim exp hom ker lg ln log sec sin sinh tan tanh"
  )
)
const limitNames = new Set(Str.split(" ")("det gcd inf lim liminf limsup max min Pr sup"))

export const isFunctionName = (text: string): boolean => functionNames.has(text) || limitNames.has(text)

export const functionName = (text: string): Name => ({ _tag: "Name", text, limits: limitNames.has(text) })

// -- Mathematical alphabets --------------------------------------------------

const exceptions: ReadonlyMap<string, string> = new Map(
  Arr.flatMap(
    [
      ["italic", "hℎ"],
      ["script", "BℬEℰFℱHℋIℐLℒMℳRℛeℯgℊoℴ"],
      ["fraktur", "CℭHℌIℑRℜZℨ"],
      ["double-struck", "CℂHℍNℕPℙQℚRℝZℤ"]
    ] as const,
    ([variant, text]) =>
      Arr.map(
        Arr.chunksOf(Arr.fromIterable(text), 2),
        ([letter, character]) => [`${variant} ${letter}`, character!] as const
      )
  )
)

const alphabets: ReadonlyArray<readonly [Variant, number]> = [
  ["bold", 0x1d400],
  ["italic", 0x1d434],
  ["bold-italic", 0x1d468],
  ["script", 0x1d49c],
  ["fraktur", 0x1d504],
  ["double-struck", 0x1d538],
  ["sans", 0x1d5a0],
  ["mono", 0x1d670],
  // Styles that TeX has no command for, as the nearest that it has
  ["script", 0x1d4d0],
  ["fraktur", 0x1d56c],
  ["sans", 0x1d5d4],
  ["sans", 0x1d608],
  ["sans", 0x1d63c]
]
const digitAlphabets: ReadonlyArray<readonly [Variant, number]> = [
  ["bold", 0x1d7ce],
  ["double-struck", 0x1d7d8],
  ["sans", 0x1d7e2],
  ["mono", 0x1d7f6],
  ["sans", 0x1d7ec]
]
const latin = Arr.fromIterable("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz")
const greek = Arr.fromIterable("ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡϴΣΤΥΦΧΨΩ∇αβγδεζηθικλμνξοπρςστυφχψω∂ϵϑϰϕϱϖ")

const styled: ReadonlyMap<string, { readonly text: string; readonly variant: Variant }> = new Map([
  ...Arr.flatMap(
    alphabets,
    ([variant, start]) =>
      Arr.map(latin, (text, index) => [String.fromCodePoint(start + index), { text, variant }] as const)
  ),
  ...Arr.flatMap(
    digitAlphabets,
    ([variant, start]) =>
      Arr.map(
        Arr.fromIterable("0123456789"),
        (text, index) => [String.fromCodePoint(start + index), { text, variant }] as const
      )
  ),
  ...Arr.flatMap(
    [["bold", 0x1d6a8], ["italic", 0x1d6e2], ["bold-italic", 0x1d71c]] as const,
    ([variant, start]) =>
      Arr.map(greek, (text, index) => [String.fromCodePoint(start + index), { text, variant }] as const)
  ),
  ...Arr.flatMap(Arr.fromIterable(exceptions), ([key, character]) => {
    const at = Str.lastIndexOf(" ")(key)
    const split = Option.getOrElse(at, () => 0)
    const variant = Str.slice(0, split)(key) as Variant
    // ℜ and ℑ have names of their own
    return letters.has(character) ? [] : [[character, { text: Str.slice(split + 1)(key), variant }] as const]
  })
])
const styledOf: ReadonlyMap<string, string> = new Map(
  Arr.reverse(
    Arr.map(Arr.fromIterable(styled), ([character, { text, variant }]) => [`${variant} ${text}`, character] as const)
  )
)

/** The character that has a style of its own, such as `ℝ`, or the text as it is when there is none. */
export const styledText = (atom: Atom): string =>
  atom.variant === undefined || atom.variant === "normal"
    ? atom.text
    : Arr.join(
      Arr.map(
        Arr.fromIterable(atom.text),
        (c) => exceptions.get(`${atom.variant} ${c}`) ?? styledOf.get(`${atom.variant} ${c}`) ?? c
      ),
      ""
    )

/** Capital Greek letters and symbols such as `∞`, which TeX has upright without being told. */
const isUpright = (text: string): boolean => letters.has(text) && !/^[α-ωϵϑϰϕϱϖϝıȷ]$/.test(text)

/** The style to show an atom with. */
export const shownVariant = (atom: Atom): Variant | undefined =>
  atom.variant ?? (atom.kind === "letter" && isUpright(atom.text) ? "normal" : undefined)

const spaceWidths: ReadonlyMap<string, number> = new Map([
  [" ", 0.25],
  ["\u00a0", 0.25],
  ["\u2009", 1 / 6],
  ["\u2006", 1 / 6],
  ["\u202f", 1 / 6],
  ["\u2005", 2 / 9],
  ["\u205f", 2 / 9],
  ["\u2004", 5 / 18],
  ["\u2002", 0.5],
  ["\u2003", 1]
])

const lookalikes: ReadonlyMap<string, string> = new Map([
  ["-", "−"],
  ["*", "∗"],
  ["·", "⋅"],
  ["⁎", "∗"],
  ["∆", "Δ"],
  ["\u2126", "Ω"],
  ["\u00b5", "μ"],
  ["〈", "⟨"],
  ["〉", "⟩"],
  ["ⅆ", "d"],
  ["ⅇ", "e"],
  ["ⅈ", "i"]
])

const primeCounts: ReadonlyMap<string, number> = new Map([["″", 2], ["‴", 3], ["⁗", 4]])

/** Text without the characters that have a style of their own, such as `𝐯`. */
export const plainLetters = replaceEach(
  /[\u{1d400}-\u{1d7ff}]/gu,
  ([character]) => styled.get(character)?.text ?? character
)

/** The character that a TeX command such as `alpha` stands for. */
export const namedCharacter = (name: string): string | undefined => characterOf.get(name)

/** Reads the characters of an equation, each as a letter or an operator, and digits together as numbers. */
export const readCharacters = (text: string, variant?: Variant): ReadonlyArray<MathNode> => {
  const out: Array<MathNode> = []
  for (const raw of text) {
    // Characters that say how to read an equation, and marks for places with nothing in them
    if (/[\u200b-\u200f\u2060-\u2064\ufeff\n\r\t⬚]|\p{Variation_Selector}/u.test(raw)) continue
    const width = spaceWidths.get(raw)
    if (width !== undefined) {
      out.push({ _tag: "Space", width })
      continue
    }
    const primes = primeCounts.get(raw)
    if (primes !== undefined) {
      for (let i = 0; i < primes; i++) out.push(operator("′"))
      continue
    }
    const known = styled.get(raw)
    const character = known?.text ?? lookalikes.get(raw) ?? raw
    const found = known === undefined || known.variant === "italic" ? variant : known.variant
    const style = found === "normal" && isUpright(character) ? undefined : found
    const last = out[out.length - 1]
    if (/^[0-9]$/.test(character)) {
      if (last?._tag === "Atom" && last.kind === "number" && last.variant === style) {
        out[out.length - 1] = { ...last, text: `${last.text}${character}` }
      } else if (isOperator(last, ".")) {
        const before = out[out.length - 2]
        const isDecimal = before?._tag === "Atom" && before.kind === "number" && before.variant === style &&
          !Str.includes(".")(before.text)
        out.splice(isDecimal ? -2 : -1, isDecimal ? 2 : 1, {
          _tag: "Atom",
          kind: "number",
          text: `${isDecimal ? before.text : ""}.${character}`,
          ...(style === undefined ? {} : { variant: style })
        })
      } else {
        out.push({
          _tag: "Atom",
          kind: "number",
          text: character,
          ...(style === undefined || style === "normal" ? {} : { variant: style })
        })
      }
    } else if (letters.has(character) || /^\p{L}\p{M}*$/u.test(character)) {
      out.push({
        _tag: "Atom",
        kind: "letter",
        text: character,
        ...(style === undefined || style === "italic" ? {} : { variant: style })
      })
    } else {
      out.push(operator(character))
    }
  }
  return out
}

/** The marks that go over a base, with their TeX commands for a letter and for more than one. */
const accentNames: ReadonlyArray<readonly [mark: string, name: string, wide: string]> = [
  ["\u0302", "hat", "widehat"],
  ["\u0303", "tilde", "widetilde"],
  ["\u0304", "bar", "overline"],
  ["\u0305", "overline", "overline"],
  ["\u20d7", "vec", "overrightarrow"],
  ["\u20d6", "overleftarrow", "overleftarrow"],
  ["\u20e1", "overleftrightarrow", "overleftrightarrow"],
  ["\u0307", "dot", "dot"],
  ["\u0308", "ddot", "ddot"],
  ["\u20db", "dddot", "dddot"],
  ["\u030c", "check", "check"],
  ["\u0306", "breve", "breve"],
  ["\u0301", "acute", "acute"],
  ["\u0300", "grave", "grave"],
  ["\u030a", "mathring", "mathring"],
  ["\u0332", "underline", "underline"]
]
const markOf: ReadonlyMap<string, string> = new Map(
  [
    ...Arr.map(accentNames, ([mark, , wide]) => [wide, mark] as const),
    ...Arr.map(accentNames, ([mark, name]) => [name, mark] as const)
  ]
)

// -- Reading TeX ------------------------------------------------------------

interface Token {
  readonly type: "command" | "character" | "open" | "close" | "sup" | "sub" | "cell" | "line" | "space"
  readonly text: string
  readonly start: number
  readonly end: number
}

const tokenTypes: Readonly<Record<string, Token["type"]>> = {
  "{": "open",
  "}": "close",
  "^": "sup",
  "_": "sub",
  "&": "cell"
}

const tokenize = (tex: string): ReadonlyArray<Token> => {
  const out: Array<Token> = []
  const pattern = /%[^\n]*(?:\n|$)|\\([a-zA-Z]+)\*?|\\([\s\S])|\s+|[\s\S]/gu
  for (const match of Str.matchAll(pattern)(tex)) {
    const text = match[0]
    const start = match.index ?? 0
    const end = start + text.length
    if (text.length > 1 && Str.startsWith("%")(text) || text === "%") continue
    if (match[1] !== undefined) {
      const isStarred = Str.endsWith("*")(text)
      // Only `\operatorname`, `\tag` and `\hspace` have a form with a star
      const takesStar = isStarred && /^(?:operatorname|tag|hspace)$/.test(match[1])
      out.push({
        type: "command",
        text: takesStar ? `${match[1]}*` : match[1],
        start,
        end: isStarred && !takesStar ? end - 1 : end
      })
      if (isStarred && !takesStar) out.push({ type: "character", text: "*", start: end - 1, end })
    } else if (match[2] !== undefined) {
      out.push({
        type: match[2] === "\\" ? "line" : "command",
        text: /\s/.test(match[2]) ? " " : match[2],
        start,
        end
      })
    } else {
      out.push({ type: tokenTypes[text] ?? (/^\s/.test(text) ? "space" : "character"), text, start, end })
    }
  }
  return out
}

const variantCommands: Readonly<Record<string, Variant>> = {
  mathrm: "normal",
  mathup: "normal",
  mathit: "italic",
  mathnormal: "italic",
  mathbf: "bold",
  boldsymbol: "bold-italic",
  bm: "bold-italic",
  mathbb: "double-struck",
  mathcal: "script",
  mathscr: "script",
  mathfrak: "fraktur",
  mathsf: "sans",
  mathtt: "mono"
}

const switchCommands: Readonly<Record<string, Variant>> = {
  rm: "normal",
  it: "italic",
  bf: "bold",
  cal: "script",
  sf: "sans",
  tt: "mono"
}

const spaceCommands: Readonly<Record<string, number>> = {
  ",": 1 / 6,
  thinspace: 1 / 6,
  ":": 2 / 9,
  ">": 2 / 9,
  medspace: 2 / 9,
  ";": 5 / 18,
  thickspace: 5 / 18,
  "!": -1 / 6,
  negthinspace: -1 / 6,
  " ": 0.25,
  nobreakspace: 0.25,
  enspace: 0.5,
  quad: 1,
  qquad: 2
}

const ignoredCommands = new Set(
  Str.split(" ")(
    "displaystyle textstyle scriptstyle scriptscriptstyle nonumber notag hline allowbreak nobreak relax strut mathstrut " +
      "big Big bigg Bigg bigl Bigl biggl Biggl bigr Bigr biggr Biggr bigm Bigm biggm Biggm centering limits nolimits"
  )
)
/** Commands whose argument has no part in what the equation says. */
const ignoredWithArgument = new Set(["label", "color", "vphantom", "vspace", "hphantom", "require"])
/** Commands that only change how their argument is spaced or sized. */
const transparentCommands = new Set(
  Str.split(" ")(
    "mathop mathbin mathrel mathord mathopen mathclose mathpunct mathinner ensuremath smash mathstrut text@"
  )
)

const textCommands: Readonly<Record<string, "bold" | "italic" | "plain">> = {
  text: "plain",
  textrm: "plain",
  textnormal: "plain",
  textup: "plain",
  textsf: "plain",
  texttt: "plain",
  mbox: "plain",
  hbox: "plain",
  textbf: "bold",
  textit: "italic",
  emph: "italic"
}

const fencedMatrices: Readonly<Record<string, readonly [string, string]>> = {
  pmatrix: ["(", ")"],
  bmatrix: ["[", "]"],
  Bmatrix: ["{", "}"],
  vmatrix: ["|", "|"],
  Vmatrix: ["‖", "‖"]
}

const withVariant = (node: MathNode, variant: Variant): MathNode => {
  switch (node._tag) {
    case "Atom": {
      if (node.kind === "operator" || node.variant !== undefined) return node
      if (variant === "normal" && (node.kind === "number" || isUpright(node.text))) return node
      return variant === "italic" ? node : { ...node, variant }
    }
    case "Row":
      return { ...node, children: Arr.map(node.children, (child) => withVariant(child, variant)) }
    case "Scripts":
      return { ...node, base: withVariant(node.base, variant) }
    case "Accent":
      return { ...node, base: withVariant(node.base, variant) }
    default:
      return node
  }
}

const readText = replaceEach(
  /\\textbackslash(?:\{\}|\s|$)|\\([\^~])\{\}|\\([#$%&_{} ,])|[{}$]|~/g,
  ([match, accent, escaped]) => accent ?? escaped ?? (Str.startsWith("\\")(match) ? "\\" : match === "~" ? " " : "")
)

/** Where to stop reading a row: at the end of a group, cell or line, or of what `\left` began. */
type Stop = "group" | "bracket"

/** Reads TeX. Anything that is not understood is kept as it is, so reading never fails. */
export const parseTex = (tex: string): MathNode => {
  const tokens = tokenize(tex)
  let at = 0
  let depth = 0

  const skipSpaces = () => {
    while (tokens[at]?.type === "space") at++
  }
  const isCommand = (name: string) => tokens[at]?.type === "command" && tokens[at]!.text === name

  /** The rest, as it is. */
  const readRest = (): MathNode => {
    const token = tokens[at]
    at = tokens.length
    return token === undefined ? emptyRow : { _tag: "Raw", tex: Str.slice(token.start)(tex) }
  }

  const nested = (read: () => MathNode): MathNode => {
    if (depth >= maxDepth) return readRest()
    depth++
    const node = read()
    depth--
    return node
  }

  /** The TeX of an argument in braces, without reading it. */
  const readRawArgument = (): string => {
    skipSpaces()
    if (tokens[at]?.type !== "open") return tokens[at] === undefined ? "" : tokens[at++]!.text
    const start = tokens[at++]!.end
    let level = 1
    while (at < tokens.length) {
      const token = tokens[at++]!
      if (token.type === "open") level++
      else if (token.type === "close" && --level === 0) return Str.slice(start, token.start)(tex)
    }
    return Str.slice(start)(tex)
  }

  /** An argument in square brackets, or `undefined` when there is none. */
  const readOption = (): MathNode | undefined => {
    const before = at
    skipSpaces()
    if (tokens[at]?.type !== "character" || tokens[at]!.text !== "[") {
      at = before
      return undefined
    }
    at++
    const node = readRow("bracket")
    if (tokens[at]?.text === "]") at++
    return node
  }

  const readArgument = (): MathNode =>
    nested(() => {
      skipSpaces()
      const token = tokens[at]
      if (token === undefined || token.type === "close" || token.type === "cell" || token.type === "line") {
        return emptyRow
      }
      // An argument without braces is one digit
      if (token.type === "character" && /^[0-9]$/.test(token.text)) {
        at++
        return { _tag: "Atom", kind: "number", text: token.text }
      }
      if (token.type === "sup" || token.type === "sub") return emptyRow
      return readItem()
    })

  const readDelimiter = (): string => {
    skipSpaces()
    const token = tokens[at]
    if (token === undefined) return ""
    at++
    if (token.type === "command") {
      if (token.text === "|") return "‖"
      return characterOf.get(token.text) ?? (/^[{}]$/.test(token.text) ? token.text : "")
    }
    return token.text === "." ? "" : token.text === "<" ? "⟨" : token.text === ">" ? "⟩" : token.text
  }

  const readFenced = (): MathNode => {
    const open = readDelimiter()
    const parts = [readRow("group")]
    let separator = ""
    while (isCommand("middle")) {
      at++
      const next = readDelimiter()
      if (separator === "") separator = next
      parts.push(readRow("group"))
    }
    let close = ""
    if (isCommand("right")) {
      at++
      close = readDelimiter()
    }
    const only = parts.length === 1 ? parts[0]! : undefined
    if (only?._tag === "Table" && only.kind === "aligned" && open === "{" && close === "") {
      return { _tag: "Fenced", open, close, separator, parts: [{ ...only, kind: "cases" }] }
    }
    return { _tag: "Fenced", open, close, separator, parts }
  }

  /** Lines of cells, up to the end of the environment or group. */
  const readLines = (): ReadonlyArray<ReadonlyArray<MathNode>> => {
    const rows: Array<Array<MathNode>> = [[readRow("group")]]
    while (at < tokens.length) {
      const token = tokens[at]!
      if (token.type === "cell") {
        at++
        rows[rows.length - 1]!.push(readRow("group"))
      } else if (token.type === "line") {
        at++
        // The space to leave after the line
        const size = /^\s*\[\s*-?[\d.]+\s*(?:pt|em|ex|mm|cm|in|px|mu|bp|pc)\s*\]/.exec(Str.slice(token.end)(tex))
        if (size !== null) { while (at < tokens.length && tokens[at]!.start < token.end + size[0].length) at++ }
        rows.push([readRow("group")])
      } else {
        break
      }
    }
    const last = rows[rows.length - 1]!
    return rows.length > 1 && last.length === 1 && isEmpty(last[0]!) ? Arr.dropRight(rows, 1) : rows
  }

  const readEnvironment = (): MathNode => {
    const name = Str.replace(/\*$/, "")(readRawArgument())
    const columns = name === "array" || name === "subarray" ? readRawArgument() : ""
    if (name === "alignat" || name === "alignedat") readRawArgument()
    if (/^(?:p|b|B|v|V)?matrix$|^aligned$|^gathered$/.test(name)) {
      const option = tokens[at]
      if (option?.text === "[" && /^\[[tbclr]\]/.test(Str.slice(option.start)(tex))) at += 3
    }
    const rows = readLines()
    if (isCommand("end")) {
      at++
      readRawArgument()
    }
    const table = (kind: Table["kind"], align?: Table["align"]): Table => ({
      _tag: "Table",
      kind,
      rows,
      ...(align === undefined ? {} : { align })
    })
    const fence = fencedMatrices[name]
    if (fence !== undefined) {
      return { _tag: "Fenced", open: fence[0], close: fence[1], separator: "", parts: [table("matrix")] }
    }
    switch (name) {
      case "matrix":
      case "smallmatrix":
        return table("matrix")
      case "array":
      case "subarray": {
        const align = Arr.map(
          Arr.fromIterable(Str.replace(/[@!>]\{[^}]*\}|[^lcr]/g, "")(columns)),
          (column) => column === "l" ? "left" as const : column === "r" ? "right" as const : "center" as const
        )
        return Arr.every(align, (column) => column === "center") ? table("matrix") : table("matrix", align)
      }
      case "cases":
      case "dcases":
        return { _tag: "Fenced", open: "{", close: "", separator: "", parts: [table("cases")] }
      case "rcases":
        return { _tag: "Fenced", open: "", close: "}", separator: "", parts: [table("cases")] }
      case "gather":
      case "gathered":
      case "multline":
        return rows.length === 1 ? rows[0]![0]! : table("gathered")
      default: {
        // `aligned`, `align`, `split`, `eqnarray` and the like. `equation` has one line.
        if (rows.length === 1) return row(rows[0]!)
        return Arr.every(rows, (cells) => cells.length === 1) ? table("gathered") : table("aligned")
      }
    }
  }

  const readCommand = (token: Token): MathNode => {
    const name = token.text
    const variant = variantCommands[name]
    if (variant !== undefined) return withVariant(readArgument(), variant)
    const toEnd = switchCommands[name]
    if (toEnd !== undefined) return withVariant(readRow("group"), toEnd)
    const width = spaceCommands[name]
    if (width !== undefined) return { _tag: "Space", width }
    const text = textCommands[name]
    if (text !== undefined) {
      return { _tag: "Text", text: readText(readRawArgument()), ...(text === "plain" ? {} : { style: text }) }
    }
    if (isFunctionName(name)) return functionName(name)
    const mark = markOf.get(name)
    if (mark !== undefined) return { _tag: "Accent", base: readArgument(), mark }
    if (ignoredCommands.has(name)) return emptyRow
    if (ignoredWithArgument.has(name)) {
      readRawArgument()
      return emptyRow
    }
    if (transparentCommands.has(name)) return readArgument()
    switch (name) {
      case "frac":
      case "dfrac":
      case "tfrac":
      case "cfrac":
        return { _tag: "Fraction", numerator: readArgument(), denominator: readArgument(), line: "bar" }
      case "sfrac":
      case "nicefrac":
        return { _tag: "Fraction", numerator: readArgument(), denominator: readArgument(), line: "slash" }
      case "binom":
      case "dbinom":
      case "tbinom":
        return inParentheses({
          _tag: "Fraction",
          numerator: readArgument(),
          denominator: readArgument(),
          line: "none"
        })
      case "genfrac": {
        const open = Str.replace(/^\\(?=[{}])/, "")(Str.trim(readRawArgument()))
        const close = Str.replace(/^\\(?=[{}])/, "")(Str.trim(readRawArgument()))
        const line = /^\s*0/.test(readRawArgument()) ? "none" as const : "bar" as const
        readRawArgument()
        const fraction: MathNode = {
          _tag: "Fraction",
          numerator: readArgument(),
          denominator: readArgument(),
          line
        }
        return open === "" && close === ""
          ? fraction
          : { _tag: "Fenced", open, close, separator: "", parts: [fraction] }
      }
      case "sqrt": {
        const index = readOption()
        return { _tag: "Root", body: readArgument(), ...(index === undefined ? {} : { index }) }
      }
      case "overset":
      case "stackrel": {
        const over = readArgument()
        return { _tag: "Stack", base: readArgument(), over }
      }
      case "underset": {
        const under = readArgument()
        return { _tag: "Stack", base: readArgument(), under }
      }
      case "xrightarrow":
      case "xleftarrow": {
        const under = readOption()
        const over = readArgument()
        return {
          _tag: "Stack",
          base: operator(name === "xrightarrow" ? "→" : "←"),
          ...(isEmpty(over) ? {} : { over }),
          ...(under === undefined ? {} : { under })
        }
      }
      case "overbrace":
        return { _tag: "Brace", base: readArgument(), position: "over" }
      case "underbrace":
        return { _tag: "Brace", base: readArgument(), position: "under" }
      case "left":
        return nested(readFenced)
      case "begin":
        return nested(readEnvironment)
      case "substack": {
        skipSpaces()
        if (tokens[at]?.type !== "open") return readArgument()
        at++
        const rows = nested(() => ({ _tag: "Table", kind: "gathered", rows: readLines() }))
        if (tokens[at]?.type === "close") at++
        return rows
      }
      case "boxed":
      case "fbox":
        return { _tag: "Enclosed", shape: "box", body: readArgument() }
      case "cancel":
        return { _tag: "Enclosed", shape: "up", body: readArgument() }
      case "bcancel":
        return { _tag: "Enclosed", shape: "down", body: readArgument() }
      case "xcancel":
        return { _tag: "Enclosed", shape: "cross", body: readArgument() }
      case "phantom":
        return { _tag: "Phantom", body: readArgument() }
      case "tag":
        return { _tag: "Tag", text: `(${readText(readRawArgument())})` }
      case "tag*":
        return { _tag: "Tag", text: readText(readRawArgument()) }
      case "operatorname":
      case "operatorname*":
        return {
          _tag: "Name",
          text: Str.trim(readText(Str.replace(/\\[,:;! ]/g, "")(readRawArgument()))),
          limits: name === "operatorname*"
        }
      case "textcolor":
        readRawArgument()
        return readArgument()
      case "hspace":
      case "hspace*":
      case "mspace":
      case "hskip":
      case "mskip":
      case "kern":
      case "mkern": {
        const size = /^\s*(-?[\d.]+)\s*(em|ex|pt|mu|cm|mm|in|px)?/.exec(
          tokens[at]?.type === "open" ? readRawArgument() : Str.slice(token.end)(tex)
        )
        const unit = { em: 1, ex: 0.43, pt: 0.1, mu: 1 / 18, cm: 2.85, mm: 0.285, in: 7.23, px: 0.075 }
        if (tokens[at - 1]?.type !== "close" && size !== null) {
          while (at < tokens.length && tokens[at]!.start < token.end + size[0].length) at++
        }
        const em = (Number(size?.[1] ?? 0) || 0) * unit[(size?.[2] ?? "em") as keyof typeof unit]
        return em === 0 ? emptyRow : { _tag: "Space", width: em }
      }
      case "bmod":
      case "mod":
        return { _tag: "Name", text: "mod", limits: false }
      case "pmod":
        return row([
          { _tag: "Space", width: 1 },
          inParentheses(row([{ _tag: "Name", text: "mod", limits: false }, readArgument()]))
        ])
      case "not": {
        const next = readArgument()
        return next._tag === "Atom" ? { ...next, text: Str.normalize("NFC")(`${next.text}\u0338`) } : next
      }
      case "|":
        return operator("‖")
      case "R":
      case "N":
      case "Z":
      case "Q":
      case "C":
        return { _tag: "Atom", kind: "letter", text: name, variant: "double-struck" }
    }
    if (/^[#$%&_{}]$/.test(name)) return operator(name)
    const character = characterOf.get(name)
    if (character === undefined) {
      // With its arguments, as they may not be part of the equation
      while (tokens[at]?.type === "open") readRawArgument()
      return { _tag: "Raw", tex: Str.trimEnd(Str.slice(token.start, tokens[at - 1]!.end)(tex)) }
    }
    return letters.has(character) ? { _tag: "Atom", kind: "letter", text: character } : operator(character)
  }

  /** A character, a command with its arguments, or a group. */
  const readItem = (): MathNode => {
    const token = tokens[at++]!
    switch (token.type) {
      case "open": {
        const node = nested(() => readRow("group"))
        if (tokens[at]?.type === "close") at++
        return node
      }
      case "command":
        return readCommand(token)
      case "character": {
        if (/^[0-9.]$/.test(token.text)) {
          // Digits together are one number, as in `12.5`
          const number = /^(?:\d+(?:\.\d+)?|\.\d+)/.exec(Str.slice(token.start, token.start + 400)(tex))?.[0]
          if (number !== undefined) {
            while (at < tokens.length && tokens[at]!.start < token.start + number.length) at++
            return { _tag: "Atom", kind: "number", text: number }
          }
        }
        return token.text === "~" ? { _tag: "Space", width: 0.25 } : row(readCharacters(token.text))
      }
      default:
        return emptyRow
    }
  }

  const readRow = (stop: Stop): MathNode => {
    const items: Array<MathNode> = []
    // Whether the last item can take a script that was not given a base
    let limits: boolean | undefined
    let primes = 0
    /** Takes what the next script belongs to. */
    const takeBase = (): MathNode => {
      const last = items.pop()
      if (last === undefined) return emptyRow
      if (!isAt(last, closers)) return last
      // `(a + b)^2` raises what the parentheses hold
      const open = Arr.findFirst(Arr.fromIterable(pairs), ([, close]) => close === (last as Atom).text)
      let level = 1
      for (let i = items.length - 1; i >= 0 && i > items.length - 256; i--) {
        if (Option.isNone(open)) break
        if (isOperator(items[i], open.value[1])) level++
        else if (isOperator(items[i], open.value[0]) && --level === 0) {
          const inner = items.splice(i)
          return {
            _tag: "Fenced",
            open: open.value[0],
            close: open.value[1],
            separator: "",
            parts: [row(Arr.drop(inner, 1))]
          }
        }
      }
      return last
    }
    const addScript = (key: "sub" | "sup", script: MathNode, isNew: boolean) => {
      const last = items[items.length - 1]
      if (!isNew && last?._tag === "Scripts") {
        const existing = last[key]
        // More scripts than an equation has are not gathered without end
        if (existing?._tag === "Row" && existing.children.length > maxDepth) return
        items[items.length - 1] = { ...last, [key]: existing === undefined ? script : row([existing, script]) }
        return
      }
      const base = takeBase()
      if (base._tag === "Brace" && base.label === undefined && (key === "sup") === (base.position === "over")) {
        items.push({ ...base, label: script })
      } else {
        items.push({ _tag: "Scripts", base, [key]: script, ...(limits === undefined ? {} : { limits }) })
      }
    }
    // Whether the last item was made by a script just before, which takes the other script as well
    let afterScript = false
    while (at < tokens.length) {
      const token = tokens[at]!
      if (token.type === "space") {
        at++
        continue
      }
      if (token.type === "close" || token.type === "cell" || token.type === "line") break
      if (stop === "bracket" && token.type === "character" && token.text === "]") break
      if (token.type === "command") {
        if (token.text === "right" || token.text === "middle" || token.text === "end") {
          // One that ends nothing is left out, so that what follows is still read
          if (depth > 0) break
          at++
          if (token.text === "end") readRawArgument()
          else readDelimiter()
          continue
        }
        if (token.text === "limits" || token.text === "nolimits") {
          at++
          limits = token.text === "limits"
          continue
        }
        if (token.text === "over" || token.text === "choose" || token.text === "atop") {
          at++
          const denominator = nested(() => readRow(stop))
          const fraction: MathNode = {
            _tag: "Fraction",
            numerator: row(items),
            denominator,
            line: token.text === "over" ? "bar" : "none"
          }
          return token.text === "choose" ? inParentheses(fraction) : fraction
        }
      }
      if (token.type === "character" && token.text === "'") {
        primes = 0
        while (tokens[at]?.type === "character" && tokens[at]!.text === "'") {
          primes++
          at++
        }
        addScript("sup", row(Arr.makeBy(primes, () => operator("′"))), !afterScript)
        afterScript = true
        continue
      }
      if (token.type === "sup" || token.type === "sub") {
        at++
        addScript(token.type, readArgument(), !afterScript)
        afterScript = true
        continue
      }
      const item = readItem()
      const isGroup = token.type === "open"
      if (!isEmpty(item) || isGroup) {
        items.push(item)
        limits = undefined
        afterScript = false
      }
    }
    return row(withPreScripts(items))
  }

  const parts: Array<MathNode> = []
  while (at < tokens.length) {
    const rows = readLines()
    parts.push(
      rows.length === 1 && rows[0]!.length === 1
        ? rows[0]![0]!
        : { _tag: "Table", kind: Arr.every(rows, (cells) => cells.length === 1) ? "gathered" : "aligned", rows }
    )
    // A bracket that closes nothing
    at++
  }
  return row(parts)
}

const inParentheses = (node: MathNode): MathNode => ({
  _tag: "Fenced",
  open: "(",
  close: ")",
  separator: "",
  parts: [node]
})

/** Gives scripts on nothing, as in `{}^{14}C`, to what comes after them. */
const withPreScripts = (items: ReadonlyArray<MathNode>): ReadonlyArray<MathNode> => {
  const out: Array<MathNode> = []
  for (const item of items) {
    const last = out[out.length - 1]
    if (last?._tag === "Scripts" && isEmpty(last.base) && !isEmpty(item) && !isAt(item, relations)) {
      out[out.length - 1] = { _tag: "PreScripts", base: item, sub: last.sub, sup: last.sup }
    } else {
      out.push(item)
    }
  }
  return out
}

// -- Spacing ----------------------------------------------------------------

/** Whether an operator is between two values, unlike the sign of a number. */
const isBetween = (items: ReadonlyArray<MathNode>, index: number): boolean => {
  const before = items[index - 1]
  return before !== undefined && index < items.length - 1 && before._tag !== "Space" &&
    !(before._tag === "Atom" && before.kind === "operator" &&
      (relations.has(before.text) || binaries.has(before.text) || pairs.has(before.text) || larges.has(before.text) ||
        before.text === ","))
}

/** Whether there is a space before and after each item of a row. */
const spacing = (items: ReadonlyArray<MathNode>, index: number): readonly [before: boolean, after: boolean] => {
  const item = items[index]!
  if (isAt(item, relations)) return [true, true]
  if (isOperator(item, "/")) return [false, false]
  if (isAt(item, binaries)) return isBetween(items, index) ? [true, true] : [false, false]
  if (isOperator(item, ",", ";")) return [false, true]
  const base = item._tag === "Scripts" ? item.base : item
  if (isLarge(base)) return [index > 0, true]
  if (base._tag === "Name") {
    const next = items[index + 1]
    return [
      index > 0 && !isAt(items[index - 1], new Set(pairs.keys())),
      !(isOperator(next, "(") || next?._tag === "Fenced")
    ]
  }
  return [false, false]
}

/**
 * The items after a function name or a large operator that it applies to: up to the next operator
 * that is between values.
 */
export const operandLength = (items: ReadonlyArray<MathNode>, from: number): number => {
  let level = 0
  for (let index = from; index < items.length; index++) {
    const item = items[index]!
    if (item._tag === "Tag") return index - from
    if (item._tag !== "Atom" || item.kind !== "operator") {
      const base = item._tag === "Scripts" ? item.base : item
      if (index > from && level === 0 && base._tag === "Name") return index - from
      continue
    }
    if (pairs.has(item.text)) level++
    else if (closers.has(item.text)) {
      if (level === 0) return index - from
      level--
    } else if (level === 0 && index > from) {
      if (relations.has(item.text) || item.text === "," || item.text === ";") return index - from
      if (/^[+−±∓]$/.test(item.text) && isBetween(items, index)) return index - from
    } else if (level === 0 && (relations.has(item.text) || item.text === "," || item.text === ";")) {
      return 0
    }
  }
  return items.length - from
}

// -- Writing TeX ------------------------------------------------------------

const texVariants: Readonly<Record<Variant, string>> = {
  normal: "mathrm",
  italic: "mathit",
  bold: "mathbf",
  "bold-italic": "boldsymbol",
  "double-struck": "mathbb",
  script: "mathcal",
  fraktur: "mathfrak",
  sans: "mathsf",
  mono: "mathtt"
}

/** Whether a command would run into a letter. */
const needsSpace = (out: string, next: string): boolean =>
  /\\[a-zA-Z]+$/.test(Str.slice(-40)(out)) && /^[a-zA-Z*]/.test(next)

const joinTex = (out: string, next: string): string => needsSpace(out, next) ? `${out} ${next}` : `${out}${next}`

/** The TeX that shows a character. */
export const characterTex = (character: string): string => {
  const name = nameOf.get(character)
  if (name !== undefined) return `\\${name}`
  if (character === "−") return "-"
  if (/^[#$%&_{}]$/.test(character)) return `\\${character}`
  if (character === "^" || character === "~") return `\\text{\\${character}{}}`
  return character
}

const escapeText = (text: string): string =>
  replaceEach(/[\\#$%&_{}^~]/g, ([character]) =>
    character === "\\"
      ? "\\textbackslash{}"
      : character === "^" || character === "~"
      ? `\\${character}{}`
      : `\\${character}`)(Str.replace(/\s+/g, " ")(text))

const spaceTex = (width: number): string => {
  const known = Arr.findFirst(
    [
      [1 / 6, "\\,"],
      [2 / 9, "\\:"],
      [5 / 18, "\\;"],
      [0.25, "\\ "],
      [0.5, "\\enspace"],
      [1, "\\quad"],
      [2, "\\qquad"],
      [-1 / 6, "\\!"]
    ] as const,
    ([size]) => Math.abs(size - width) < 0.01
  )
  return Option.match(known, {
    onNone: () => `\\hspace{${Num.round(width, 2)}em}`,
    onSome: ([, tex]) => tex
  })
}

/** Whether something is taller than a line, so that the brackets around it have to grow. */
const isTall = (node: MathNode): boolean => {
  switch (node._tag) {
    case "Fraction":
      return node.line !== "slash"
    case "Table":
    case "Stack":
    case "Brace":
      return true
    case "Row":
      return Arr.some(node.children, isTall)
    case "Scripts":
      return isLarge(node.base) || isTall(node.base) || (node.sup !== undefined && isTall(node.sup))
    case "Fenced":
      return node.open === "" || node.close === "" || Arr.some(node.parts, isTall)
    case "Root":
    case "Enclosed":
    case "Phantom":
      return isTall(node.body)
    case "Accent":
    case "PreScripts":
      return isTall(node.base)
    default:
      return false
  }
}

/** TeX refuses a prime after something that has a superscript. */
const canHavePrime = (node: MathNode | undefined): boolean =>
  node !== undefined && (node._tag === "Atom" ? node.kind !== "operator" || node.text === "′" || node.text === ")" : (
    node._tag === "Name" || node._tag === "Accent" || (node._tag === "Scripts" && node.sup === undefined)
  ))

const rowTex = (items: ReadonlyArray<MathNode>, tight: boolean): string => {
  const out: Array<string> = []
  // The last piece that is not empty: joining a long equation piece by piece would copy it every time
  let last = ""
  const add = (text: string) => {
    if (text === "") return
    out.push(text)
    last = text
  }
  for (let index = 0; index < items.length; index++) {
    const item = items[index]!
    const [before, after] = tight ? [false, false] : spacing(items, index)
    let piece: string
    if (item._tag === "Atom" && item.variant !== undefined) {
      const command = atomCommand(item)
      let text = ""
      let next: MathNode | undefined = item
      while (next?._tag === "Atom" && next.variant !== undefined && atomCommand(next) === command) {
        text = joinTex(text, atomText(next))
        next = items[++index]
      }
      index--
      piece = `\\${command}{${text}}`
    } else if (isOperator(item, "′") && canHavePrime(items[index - 1])) {
      // A prime typed after a letter, which already looks raised
      piece = "'"
    } else {
      piece = nodeTex(item, tight)
    }
    if (before && out.length > 0 && !Str.endsWith(" ")(last)) add(" ")
    if (needsSpace(last, piece)) add(" ")
    add(piece)
    if (after && index < items.length - 1) add(" ")
  }
  return Arr.join(out, "")
}

const atomText = (atom: Atom): string => Arr.join(Arr.map(Arr.fromIterable(atom.text), characterTex), "")

/** `\mathbf` has no Greek letters. */
const atomCommand = (atom: Atom): string =>
  atom.variant === "bold" && !/^[\dA-Za-z.]+$/.test(atom.text) ? "boldsymbol" : texVariants[atom.variant ?? "italic"]

const scriptTex = (mark: "^" | "_", node: MathNode): string => {
  if (mark === "^") {
    const items = childrenOf(node)
    const primes = Arr.takeWhile(items, (item) => isOperator(item, "′")).length
    if (primes > 0) {
      const rest = Arr.drop(items, primes)
      return `${Str.repeat(primes)("'")}${rest.length === 0 ? "" : scriptTex("^", row(rest))}`
    }
  }
  const tex = nodeTex(node, true)
  return /^[0-9a-zA-Z]$/.test(tex) ? `${mark}${tex}` : `${mark}{${tex}}`
}

const scriptsTex = (sub: MathNode | undefined, sup: MathNode | undefined): string =>
  `${sub === undefined ? "" : scriptTex("_", sub)}${sup === undefined ? "" : scriptTex("^", sup)}`

const baseTex = (base: MathNode, tight: boolean): string => {
  const tex = nodeTex(base, tight)
  switch (base._tag) {
    case "Row":
    case "Scripts":
    case "PreScripts":
    case "Brace":
    case "Raw":
    case "Space":
      return `{${tex}}`
    case "Fraction":
      return base.line === "bar" ? tex : `{${tex}}`
    default:
      return tex
  }
}

const delimiterTex = (delimiter: string): string =>
  delimiter === "" ? "." : delimiter === "‖" ? "\\|" : characterTex(delimiter)

const matrixNames = new Map(
  Arr.map(Record.toEntries(fencedMatrices), ([name, [open, close]]) => [`${open}${close}`, name])
)

const fencedTex = (node: Extract<MathNode, { readonly _tag: "Fenced" }>, tight: boolean): string => {
  const only = node.parts.length === 1 ? node.parts[0]! : undefined
  if (only?._tag === "Table") {
    const matrix = only.kind === "matrix" && only.align === undefined
      ? matrixNames.get(`${node.open}${node.close}`)
      : undefined
    if (matrix !== undefined) return environmentTex(matrix, only)
    if (only.kind === "cases" && node.open === "{" && node.close === "") return environmentTex("cases", only)
    if (only.kind === "cases" && node.open === "" && node.close === "}") return environmentTex("rcases", only)
  }
  if (only?._tag === "Fraction" && only.line === "none" && node.open === "(" && node.close === ")") {
    return `\\binom{${nodeTex(only.numerator, tight)}}{${nodeTex(only.denominator, tight)}}`
  }
  const parts = Arr.map(node.parts, (part) => nodeTex(part, tight))
  const isPlain = !isTall(node) && !(node.open === node.close && node.parts.length > 1)
  if (isPlain) {
    const separator = node.separator === "," || node.separator === ";"
      ? `${node.separator} `
      : node.separator === ""
      ? " "
      : ` ${delimiterTex(node.separator)} `
    return joinTex(joinTex(characterTex(node.open), Arr.join(parts, separator)), delimiterTex(node.close))
  }
  const separator = /^[,;]?$/.test(node.separator)
    ? `${node.separator} `
    : ` \\middle${delimiterTex(node.separator)} `
  return joinTex(joinTex(`\\left${delimiterTex(node.open)}`, ` ${Arr.join(parts, separator)} `), "\\right") +
    delimiterTex(node.close)
}

const environmentTex = (name: string, table: Table, columns = ""): string => {
  const lines = Arr.map(table.rows, (cells, index) => {
    const line = Str.trimStart(Arr.join(Arr.map(cells, (cell) => nodeTex(cell, false)), " & "))
    // `\\ [` is the start of a space to leave after the line
    return index > 0 && Str.startsWith("[")(line) ? `{}${line}` : line
  })
  return `\\begin{${name}}${columns} ${Arr.join(lines, " \\\\ ")} \\end{${name}}`
}

const tableTex = (table: Table, tight: boolean): string => {
  switch (table.kind) {
    case "aligned":
      return environmentTex("aligned", table)
    case "gathered":
      return tight
        ? `\\substack{${Arr.join(Arr.map(table.rows, (cells) => rowTex(cells, true)), " \\\\ ")}}`
        : environmentTex("gathered", table)
    case "cases":
      return environmentTex("array", table, "{ll}")
    case "matrix": {
      if (table.align === undefined) return environmentTex("matrix", table)
      const columns = Arr.map(table.align, (align) => align === "left" ? "l" : align === "right" ? "r" : "c")
      return environmentTex("array", table, `{${Arr.join(columns, "")}}`)
    }
  }
}

const optionTex = (tex: string): string => Str.includes("]")(tex) ? `[{${tex}}]` : `[${tex}]`

const nodeTex = (node: MathNode, tight: boolean): string => {
  const argument = (child: MathNode) => `{${nodeTex(child, tight)}}`
  switch (node._tag) {
    case "Row":
      return rowTex(node.children, tight)
    case "Atom":
      return node.variant === undefined ? atomText(node) : `\\${atomCommand(node)}{${atomText(node)}}`
    case "Name":
      return node.text === "mod"
        ? "\\bmod"
        : isFunctionName(node.text)
        ? `\\${node.text}`
        : `\\operatorname${node.limits ? "*" : ""}{${escapeText(node.text)}}`
    case "Text":
      return node.text.length === 0
        ? ""
        : `\\${node.style === "bold" ? "textbf" : node.style === "italic" ? "textit" : "text"}{${
          escapeText(node.text)
        }}`
    case "Space":
      return spaceTex(node.width)
    case "Raw":
      return node.tex
    case "Fraction":
      return node.line === "none"
        ? `\\genfrac{}{}{0pt}{}${argument(node.numerator)}${argument(node.denominator)}`
        : `\\${node.line === "slash" ? "sfrac" : "frac"}${argument(node.numerator)}${argument(node.denominator)}`
    case "Root": {
      const index = node.index === undefined || isEmpty(node.index) ? "" : nodeTex(node.index, true)
      return `\\sqrt${index === "" ? "" : optionTex(index)}${argument(node.body)}`
    }
    case "Scripts": {
      const usual = isLarge(node.base) ? !isIntegral(node.base) : node.base._tag === "Name" && node.base.limits
      const limits = node.limits === undefined || node.limits === usual ||
          !(isLarge(node.base) || node.base._tag === "Name")
        ? ""
        : node.limits
        ? "\\limits"
        : "\\nolimits"
      return `${isEmpty(node.base) ? "{}" : baseTex(node.base, tight)}${limits}${scriptsTex(node.sub, node.sup)}`
    }
    case "PreScripts":
      return `{}${scriptsTex(node.sub, node.sup)}${baseTex(node.base, tight)}`
    case "Stack": {
      const isArrow = isOperator(node.base, "→", "←")
      if (isArrow) {
        const under = node.under === undefined ? "" : optionTex(nodeTex(node.under, true))
        return `\\${isOperator(node.base, "→") ? "xrightarrow" : "xleftarrow"}${under}{${
          node.over === undefined ? "" : nodeTex(node.over, true)
        }}`
      }
      const base = node.under === undefined
        ? nodeTex(node.base, tight)
        : `\\underset{${nodeTex(node.under, true)}}${argument(node.base)}`
      return node.over === undefined ? base : `\\overset{${nodeTex(node.over, true)}}{${base}}`
    }
    case "Accent": {
      const isSingle = node.base._tag === "Atom" && Str.length(node.base.text) === 1
      const known = Arr.findFirst(accentNames, ([mark]) => mark === node.mark)
      return Option.match(known, {
        onNone: () => nodeTex(node.base, tight),
        onSome: ([, name, wide]) => `\\${isSingle ? name : wide}${argument(node.base)}`
      })
    }
    case "Brace":
      return `\\${node.position}brace${argument(node.base)}${
        node.label === undefined ? "" : scriptTex(node.position === "over" ? "^" : "_", node.label)
      }`
    case "Fenced":
      return fencedTex(node, tight)
    case "Table":
      return tableTex(node, tight)
    case "Enclosed": {
      const command = { box: "boxed", up: "cancel", down: "bcancel", cross: "xcancel" }[node.shape]
      return `\\${command}${argument(node.body)}`
    }
    case "Phantom":
      return `\\phantom${argument(node.body)}`
    case "Tag": {
      const inner = /^\((.*)\)$/s.exec(node.text)?.[1]
      return inner === undefined ? `\\tag*{${escapeText(node.text)}}` : `\\tag{${escapeText(inner)}}`
    }
  }
}

/** Writes an equation as TeX, on one line. */
export const toTex = (node: MathNode): string => Str.trimStart(Str.replace(/(?:\\?\s)+$/, "")(nodeTex(node, false)))

// -- Writing text -----------------------------------------------------------

/** Text on one line, or raised or lowered. */
export interface MathText {
  readonly text: string
  readonly script?: "superscript" | "subscript" | undefined
}

const raised: ReadonlyMap<string, string> = new Map(
  Arr.zip(Arr.fromIterable("0123456789+−n′"), Arr.fromIterable("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻ⁿ′"))
)
const lowered: ReadonlyMap<string, string> = new Map(
  Arr.zip(Arr.fromIterable("0123456789+−i"), Arr.fromIterable("₀₁₂₃₄₅₆₇₈₉₊₋ᵢ"))
)

const flatText = (parts: ReadonlyArray<MathText>): string =>
  Arr.join(
    Arr.map(parts, ({ script, text }) => {
      if (script === undefined) return text
      const known = Arr.map(Arr.fromIterable(text), (c) => (script === "superscript" ? raised : lowered).get(c))
      if (Arr.every(known, (character) => character !== undefined)) return Arr.join(known as Array<string>, "")
      const mark = script === "superscript" ? "^" : "_"
      return Arr.fromIterable(text).length === 1 || /^[a-zA-Z]+$/.test(text) ? `${mark}${text}` : `${mark}(${text})`
    }),
    ""
  )

const lineText = (node: MathNode, tight = false): string => flatText(textParts(node, tight))

const isSingle = (node: MathNode): boolean =>
  node._tag !== "Row" && node._tag !== "Fraction" && node._tag !== "Table" && node._tag !== "Raw"

const textIn = (node: MathNode, isPlain: boolean): string => {
  const text = lineText(node)
  return isPlain ? text : `(${text})`
}

const scriptText = (script: "superscript" | "subscript", node: MathNode | undefined): ReadonlyArray<MathText> => {
  const text = node === undefined ? "" : lineText(node, true)
  return text === "" ? [] : [{ text, script }]
}

/** Whether letters of a style are told apart from others by their shape, as `ℝ` is. */
const hasOwnShape = (variant: Variant | undefined): boolean =>
  variant === "double-struck" || variant === "script" || variant === "fraktur"

const textParts = (node: MathNode, tight: boolean): ReadonlyArray<MathText> => {
  switch (node._tag) {
    case "Row": {
      const out: Array<MathText> = []
      Arr.forEach(node.children, (item, index) => {
        const parts = textParts(item, tight)
        const [before, after] = spacing(node.children, index)
        const last = out[out.length - 1]
        if (before && !tight && last !== undefined && !Str.endsWith(" ")(last.text)) out.push({ text: " " })
        for (const part of parts) out.push(part)
        // Without a space, the name of a function runs into what comes after it
        const isName = item._tag === "Name" || (item._tag === "Scripts" && item.base._tag === "Name")
        if (after && (!tight || isName) && index < node.children.length - 1) out.push({ text: " " })
      })
      return out
    }
    case "Atom":
      return [{ text: hasOwnShape(node.variant) ? styledText(node) : node.text }]
    case "Name":
    case "Text":
      return [{ text: node.text }]
    case "Space":
      return node.width > 0.15 ? [{ text: " " }] : []
    case "Raw":
      return [{ text: node.tex }]
    case "Fraction": {
      if (node.line === "none") return [{ text: `${lineText(node.numerator)}, ${lineText(node.denominator)}` }]
      const isProduct = isSingle(node.numerator) ||
        Arr.every(
          childrenOf(node.numerator),
          (item) =>
            isSingle(item) && item._tag !== "Name" && item._tag !== "Space" &&
            !(item._tag === "Scripts" && item.base._tag === "Name") &&
            !(item._tag === "Atom" && item.kind === "operator")
        )
      return [{
        text: `${textIn(node.numerator, isProduct && node.numerator._tag !== "Fraction")}/${
          textIn(node.denominator, isSingle(node.denominator))
        }`
      }]
    }
    case "Root": {
      const index = node.index === undefined ? "" : lineText(node.index, true)
      const body = textIn(node.body, isSingle(node.body) && node.body._tag !== "Scripts")
      return [
        ...(index !== "" && index !== "2" ? [{ text: index, script: "superscript" as const }] : []),
        { text: `√${body}` }
      ]
    }
    case "Scripts":
      return [
        ...(isSingle(node.base) || isEmpty(node.base)
          ? textParts(node.base, tight)
          : [{ text: `(${lineText(node.base)})` }]),
        ...scriptText("subscript", node.sub),
        ...scriptText("superscript", node.sup)
      ]
    case "PreScripts":
      return [
        ...scriptText("subscript", node.sub),
        ...scriptText("superscript", node.sup),
        ...textParts(node.base, tight)
      ]
    case "Stack":
      return [
        ...textParts(node.base, tight),
        ...scriptText("subscript", node.under),
        ...scriptText("superscript", node.over)
      ]
    case "Accent": {
      const text = lineText(node.base, tight)
      return [{ text: Arr.fromIterable(text).length === 1 ? Str.normalize("NFC")(`${text}${node.mark}`) : text }]
    }
    case "Brace":
      return [
        ...(isSingle(node.base) ? textParts(node.base, tight) : [{ text: `(${lineText(node.base)})` }]),
        ...scriptText(node.position === "over" ? "superscript" : "subscript", node.label)
      ]
    case "Fenced":
      return [
        { text: node.open },
        ...Arr.flatMap(node.parts, (part, index) => [
          ...(index === 0 ? [] : [{ text: node.separator === "," ? ", " : ` ${node.separator} ` }]),
          ...textParts(part, tight)
        ]),
        { text: node.close }
      ]
    case "Table": {
      const cells = node.kind === "matrix" ? ", " : node.kind === "cases" ? " " : ""
      return [{
        text: Arr.join(
          Arr.map(node.rows, (line) =>
            node.kind === "aligned" || node.kind === "gathered"
              ? lineText(row(line))
              : Arr.join(Arr.map(line, (cell) => lineText(cell)), cells)),
          "; "
        )
      }]
    }
    case "Enclosed":
      return textParts(node.body, tight)
    case "Phantom":
      return []
    case "Tag":
      return [{ text: ` ${node.text}` }]
  }
}

/** An equation on one line, for formats that cannot lay one out. */
export const mathParts = (tex: string): ReadonlyArray<MathText> => {
  const out: Array<MathText> = []
  for (const part of textParts(parseTex(tex), false)) {
    const last = out[out.length - 1]
    if (part.text === "") continue
    if (last !== undefined && last.script === part.script) {
      out[out.length - 1] = { ...last, text: `${last.text}${part.text}` }
    } else out.push(part)
  }
  return out
}

/** An equation as text on one line, such as `x = (−b ± √(b² − 4ac))/(2a)`. */
export const mathText = (tex: string): string => Str.trim(flatText(mathParts(tex)))
