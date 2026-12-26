/**
 * Pictures of a file as addresses that browsers take, and the filters that change their colors.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Base64 from "effect/encoding/Base64"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { Color } from "../colorGlyphs/paint.ts"
import { tryInspectImage } from "../images.ts"
import { decodeMetafile } from "./metafile.ts"
import { type Canvas, shown } from "./svgCanvas.ts"

export interface PictureFile {
  readonly href: string
  /** In points, as the picture is without being stretched. */
  readonly width: number
  readonly height: number
}

const startsWith = (bytes: Uint8Array, text: string): boolean =>
  String.fromCharCode(...bytes.subarray(0, text.length)) === text

const files = new WeakMap<Uint8Array, PictureFile>()

const cssRelativeLengthUnits: ReadonlySet<string> = new Set([
  "em",
  "rem",
  "ex",
  "rex",
  "cap",
  "rcap",
  "ch",
  "rch",
  "ic",
  "ric",
  "lh",
  "rlh",
  "vw",
  "vh",
  "vi",
  "vb",
  "vmin",
  "vmax",
  "svw",
  "svh",
  "svi",
  "svb",
  "svmin",
  "svmax",
  "lvw",
  "lvh",
  "lvi",
  "lvb",
  "lvmin",
  "lvmax",
  "dvw",
  "dvh",
  "dvi",
  "dvb",
  "dvmin",
  "dvmax",
  "cqw",
  "cqh",
  "cqi",
  "cqb",
  "cqmin",
  "cqmax"
])

const isCssWs = (ch: string): boolean => ch === " " || ch === "\t" || ch === "\n" || ch === "\r" || ch === "\f"

const isCssSep = (ch: string): boolean => ch === "\u0000" || isCssWs(ch)

const trimCssSep = (s: string): string => {
  let start = 0
  let end = s.length
  while (start < end && (s[start] === "\u0000" || isCssWs(s[start]!))) start++
  while (end > start && (s[end - 1] === "\u0000" || isCssWs(s[end - 1]!))) end--
  return Str.slice(start, end)(s)
}

const unescapeCssIdent = (s: string): string | undefined => {
  if (!Str.includes("\\")(s)) return s
  const out: Array<string> = []
  let i = 0
  const n = s.length
  while (i < n) {
    const ch = s[i]!
    if (ch === "\\") {
      if (i + 1 >= n) return undefined
      const next = s[i + 1]!
      if (next === "\n" || next === "\r" || next === "\f") return undefined
      const hexMatch = /^[0-9a-fA-F]{1,6}/.exec(Str.slice(i + 1, i + 7)(s))
      if (hexMatch !== null) {
        const cp = Number.parseInt(hexMatch[0], 16)
        out.push(
          cp > 0 && cp <= 0x10ffff && !Num.between(cp, { minimum: 0xd800, maximum: 0xdfff })
            ? String.fromCodePoint(cp)
            : "\ufffd"
        )
        i += 1 + hexMatch[0].length
        if (i < n && s[i] === "\r" && i + 1 < n && s[i + 1] === "\n") i += 2
        else if (i < n && isCssWs(s[i]!)) i++
      } else {
        out.push(next)
        i += 2
      }
    } else {
      out.push(ch)
      i++
    }
  }
  return Arr.join(out, "")
}

const readCssIdent = (src: string, start: number): { readonly ident: string; readonly end: number } | undefined => {
  const n = src.length
  if (start >= n) return undefined
  const first = src[start]!
  if (first >= "0" && first <= "9") return undefined
  if (first === "-") {
    if (start + 1 >= n) return undefined
    const second = src[start + 1]!
    if (second >= "0" && second <= "9") return undefined
    if (second !== "-" && second !== "\\" && !/[a-zA-Z_]/.test(second) && !(second > "\u007f")) return undefined
  }
  const out: Array<string> = []
  let i = start
  while (i < n) {
    const ch = src[i]!
    if (ch === "\\") {
      if (i + 1 >= n) return undefined
      const next = src[i + 1]!
      if (next === "\n" || next === "\r" || next === "\f") return undefined
      const hexMatch = /^[0-9a-fA-F]{1,6}/.exec(Str.slice(i + 1, i + 7)(src))
      if (hexMatch !== null) {
        const cp = Number.parseInt(hexMatch[0], 16)
        out.push(
          cp > 0 && cp <= 0x10ffff && !Num.between(cp, { minimum: 0xd800, maximum: 0xdfff })
            ? String.fromCodePoint(cp)
            : "\ufffd"
        )
        i += 1 + hexMatch[0].length
        if (i < n && src[i] === "\r" && i + 1 < n && src[i + 1] === "\n") i += 2
        else if (i < n && isCssWs(src[i]!)) i++
      } else {
        out.push(next)
        i += 2
      }
    } else if (/[a-zA-Z0-9_-]/.test(ch) || ch > "\u007f") {
      out.push(ch)
      i++
    } else {
      break
    }
  }
  if (out.length === 0) return undefined
  return { ident: Arr.join(out, ""), end: i }
}

const parseDecimalRat = (rawNum: string, allowTruncate = false): readonly [bigint, bigint] | undefined => {
  const m = /^([+-]?)(\d*)(?:\.(\d*))?(?:e([+-]?\d+))?$/i.exec(rawNum)
  if (m === null) return undefined
  const neg = m[1] === "-"
  const intPart = m[2] ?? ""
  const rawFrac = m[3] ?? ""
  if (intPart === "" && rawFrac === "") return undefined
  let fracEnd = rawFrac.length
  while (fracEnd > 0 && rawFrac[fracEnd - 1] === "0") fracEnd--
  const fracPart = fracEnd === rawFrac.length ? rawFrac : Str.slice(0, fracEnd)(rawFrac)
  const combined = intPart + fracPart
  let lead = 0
  while (lead < combined.length && combined[lead] === "0") lead++
  if (lead === combined.length) return [0n, 1n]
  let end = combined.length
  while (end > lead && combined[end - 1] === "0") end--
  const trailingZeros = combined.length - end
  let sigDigits = Str.slice(lead, end)(combined)
  let dropped = 0
  if (allowTruncate && sigDigits.length > 100) {
    dropped = sigDigits.length - 100
    sigDigits = Str.slice(0, 100)(sigDigits)
    let sigEnd = sigDigits.length
    while (sigEnd > 0 && sigDigits[sigEnd - 1] === "0") sigEnd--
    dropped += sigDigits.length - sigEnd
    sigDigits = Str.slice(0, sigEnd)(sigDigits)
  }
  const exp = m[4] !== undefined ? Number.parseInt(m[4], 10) : 0
  if (!Number.isFinite(exp)) return undefined
  const netExp = exp - fracPart.length + trailingZeros + dropped
  if (Math.abs(netExp) > 2000 || sigDigits.length > 2000) return undefined
  const rawInt = BigInt(sigDigits)
  const signed = neg ? -rawInt : rawInt
  return netExp >= 0
    ? [signed * (10n ** BigInt(netExp)), 1n]
    : [signed, 10n ** BigInt(-netExp)]
}

const ratToNumber = (num: bigint, den: bigint): number => {
  if (num <= 0n || den <= 0n) return 0
  let exp = num.toString(2).length - den.toString(2).length
  if (exp >= 0) {
    if (num < (den << BigInt(exp))) exp--
    else if (num >= (den << BigInt(exp + 1))) exp++
  } else {
    if ((num << BigInt(-exp)) < den) exp--
    else if ((num << BigInt(-exp - 1)) >= den) exp++
  }
  if (exp > 1023) return Infinity
  if (exp < -1075) return 0
  const prec = exp >= -1022 ? 53 : Math.max(0, exp + 1075)
  const k = prec - 1 - exp
  const scaledNum = k >= 0 ? num << BigInt(k) : num
  const scaledDen = k >= 0 ? den : den << BigInt(-k)
  let q = scaledNum / scaledDen
  const rem = scaledNum % scaledDen
  const twiceRem = rem << 1n
  if (twiceRem > scaledDen || (twiceRem === scaledDen && (q & 1n) === 1n)) q += 1n
  const scalePow = -k
  if (scalePow > 1000) return (Number(q) * 2 ** (scalePow - 512)) * 2 ** 512
  if (scalePow < -1000) {
    const half = Math.trunc(scalePow / 2)
    return (Number(q) * 2 ** half) * 2 ** (scalePow - half)
  }
  return Number(q) * 2 ** scalePow
}

const cssUnitToPtRat = (unit: string): readonly [bigint, bigint] | undefined =>
  unit === "pt"
    ? [1n, 1n]
    : unit === "px"
    ? [3n, 4n]
    : unit === "pc"
    ? [12n, 1n]
    : unit === "in"
    ? [72n, 1n]
    : unit === "cm"
    ? [3600n, 127n]
    : unit === "mm"
    ? [360n, 127n]
    : unit === "q"
    ? [90n, 127n]
    : undefined

const evalCssMathPx = (
  raw: string,
  allowNonPositive = false,
  emRat?: readonly [bigint, bigint],
  outRat?: { value?: readonly [bigint, bigint] }
): number | "auto" | undefined => {
  const expr = trimCssSep(raw)
  if (expr === "") return undefined
  type Rat = readonly [bigint, bigint]
  type Dim = {
    readonly len: number
    readonly ang: number
    readonly time: number
    readonly freq: number
    readonly res: number
  }
  const dimNum: Dim = { len: 0, ang: 0, time: 0, freq: 0, res: 0 }
  const dimLen: Dim = { len: 1, ang: 0, time: 0, freq: 0, res: 0 }
  const dimAng: Dim = { len: 0, ang: 1, time: 0, freq: 0, res: 0 }
  const dimTime: Dim = { len: 0, ang: 0, time: 1, freq: 0, res: 0 }
  const dimFreq: Dim = { len: 0, ang: 0, time: 0, freq: 1, res: 0 }
  const dimRes: Dim = { len: 0, ang: 0, time: 0, freq: 0, res: 1 }
  const sameDim = (a: Dim, b: Dim): boolean =>
    a.len === b.len && a.ang === b.ang && a.time === b.time && a.freq === b.freq && a.res === b.res
  const isNumDim = (d: Dim): boolean => d.len === 0 && d.ang === 0 && d.time === 0 && d.freq === 0 && d.res === 0
  const isLenDim = (d: Dim): boolean => d.len === 1 && d.ang === 0 && d.time === 0 && d.freq === 0 && d.res === 0
  const isAngDim = (d: Dim): boolean => d.len === 0 && d.ang === 1 && d.time === 0 && d.freq === 0 && d.res === 0
  type MathAst =
    | { readonly _tag: "num"; readonly rat: Rat; readonly negZero?: boolean }
    | { readonly _tag: "len"; readonly rat: Rat; readonly unit: string | undefined; readonly negZero?: boolean }
    | { readonly _tag: "flt"; readonly value: number }
    | { readonly _tag: "bin"; readonly op: "+" | "-" | "*" | "/"; readonly left: MathAst; readonly right: MathAst }
    | { readonly _tag: "fn"; readonly name: "min" | "max"; readonly args: ReadonlyArray<MathAst> }
    | {
      readonly _tag: "v4fn"
      readonly name: string
      readonly strategy: string | undefined
      readonly argIsAngle?: boolean
      readonly args: ReadonlyArray<MathAst>
    }
    | {
      readonly _tag: "clamp"
      readonly min: MathAst | undefined
      readonly val: MathAst
      readonly max: MathAst | undefined
    }
  type ParsedNode = { readonly ast: MathAst; readonly dim: Dim }
  const relUnits = new Set<string>()
  let hasFloatNode = false
  const gcdBig = (a: bigint, b: bigint): bigint => {
    let x = a < 0n ? -a : a
    let y = b < 0n ? -b : b
    while (y !== 0n) {
      const r = x % y
      x = y
      y = r
    }
    return x
  }
  const reduceRat = (num: bigint, den: bigint): Rat | undefined => {
    if (den === 0n) return undefined
    let nVal = num
    let dVal = den
    if (dVal < 0n) {
      nVal = -nVal
      dVal = -dVal
    }
    if (nVal === 0n) return [0n, 1n]
    const g = gcdBig(nVal, dVal)
    nVal /= g
    dVal /= g
    if ((nVal < 0n ? -nVal : nVal).toString(2).length > 65536 || dVal.toString(2).length > 65536) return undefined
    return [nVal, dVal]
  }
  const cmpRat = (a: Rat, b: Rat): number => {
    const diff = a[0] * b[1] - b[0] * a[1]
    return diff < 0n ? -1 : diff > 0n ? 1 : 0
  }
  let pos = 0
  const n = expr.length
  const skipSep = (): boolean => {
    let sawWs = false
    while (pos < n) {
      const ch = expr[pos]!
      if (ch === "\u0000") {
        pos++
      } else if (isCssWs(ch)) {
        sawWs = true
        pos++
      } else {
        break
      }
    }
    return sawWs
  }
  const cssV4MathFns: ReadonlySet<string> = new Set([
    "calc",
    "min",
    "max",
    "clamp",
    "hypot",
    "abs",
    "sign",
    "round",
    "mod",
    "rem",
    "pow",
    "sqrt",
    "log",
    "exp",
    "sin",
    "cos",
    "tan",
    "asin",
    "acos",
    "atan",
    "atan2"
  ])
  const parseMathFn = (depth: number): ParsedNode | undefined => {
    if (depth > 64) return undefined
    skipSep()
    if (pos >= n) return undefined
    const id = readCssIdent(expr, pos)
    if (id === undefined || id.end >= n || expr[id.end] !== "(") return undefined
    const fnName = Str.toLowerCase(id.ident)
    if (!cssV4MathFns.has(fnName)) return undefined
    pos = id.end + 1
    let roundStrategy: string | undefined
    if (fnName === "round") {
      skipSep()
      const stratId = readCssIdent(expr, pos)
      if (stratId !== undefined) {
        const sk = Str.toLowerCase(stratId.ident)
        if (sk === "nearest" || sk === "up" || sk === "down" || sk === "to-zero") {
          roundStrategy = sk
          pos = stratId.end
          skipSep()
          if (pos >= n || expr[pos] !== ",") return undefined
          pos++
        }
      }
    }
    const args: Array<ParsedNode | undefined> = []
    while (true) {
      skipSep()
      let arg: ParsedNode | undefined
      const allowNone = fnName === "clamp" && (args.length === 0 || args.length === 2)
      const noneId = allowNone ? readCssIdent(expr, pos) : undefined
      if (noneId !== undefined && Str.toLowerCase(noneId.ident) === "none") {
        pos = noneId.end
        arg = undefined
      } else {
        arg = parseExpr(depth + 1)
        if (arg === undefined) return undefined
      }
      args.push(arg)
      skipSep()
      if (pos >= n) return undefined
      if (expr[pos] === ")") {
        pos++
        break
      }
      if (expr[pos] === "," && fnName !== "calc") {
        pos++
        continue
      }
      return undefined
    }
    if (fnName === "calc") return args[0]
    if (fnName === "clamp") {
      if (args.length !== 3) return undefined
      const minArg = args[0]
      const valArg = args[1]
      const maxArg = args[2]
      if (valArg === undefined) return undefined
      if (minArg !== undefined && !sameDim(minArg.dim, valArg.dim)) return undefined
      if (maxArg !== undefined && !sameDim(maxArg.dim, valArg.dim)) return undefined
      return {
        ast: { _tag: "clamp", min: minArg?.ast, val: valArg.ast, max: maxArg?.ast },
        dim: valArg.dim
      }
    }
    if (fnName === "min" || fnName === "max") {
      const first = args[0]
      if (first === undefined) return undefined
      const astArgs: Array<MathAst> = [first.ast]
      for (let i = 1; i < args.length; i++) {
        const a = args[i]
        if (a === undefined || !sameDim(a.dim, first.dim)) return undefined
        astArgs.push(a.ast)
      }
      return { ast: { _tag: "fn", name: fnName === "min" ? "min" : "max", args: astArgs }, dim: first.dim }
    }
    const astArgs: Array<MathAst> = []
    for (const a of args) {
      if (a === undefined) return undefined
      astArgs.push(a.ast)
    }
    if (fnName === "abs") {
      if (args.length !== 1) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: args[0]!.dim }
    }
    if (fnName === "sign") {
      if (args.length !== 1) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: dimNum }
    }
    if (fnName === "round") {
      if (args.length !== 1 && args.length !== 2) return undefined
      if (args.length === 1) {
        if (!isNumDim(args[0]!.dim)) return undefined
        return {
          ast: { _tag: "v4fn", name: fnName, strategy: roundStrategy ?? "nearest", args: astArgs },
          dim: dimNum
        }
      }
      if (!sameDim(args[0]!.dim, args[1]!.dim)) return undefined
      return {
        ast: { _tag: "v4fn", name: fnName, strategy: roundStrategy ?? "nearest", args: astArgs },
        dim: args[0]!.dim
      }
    }
    if (fnName === "mod" || fnName === "rem") {
      if (args.length !== 2 || !sameDim(args[0]!.dim, args[1]!.dim)) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: args[0]!.dim }
    }
    hasFloatNode = true
    if (fnName === "hypot") {
      const first = args[0]!
      for (let i = 1; i < args.length; i++) {
        if (!sameDim(args[i]!.dim, first.dim)) return undefined
      }
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: first.dim }
    }
    if (fnName === "sqrt" || fnName === "exp") {
      if (args.length !== 1 || !isNumDim(args[0]!.dim)) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: dimNum }
    }
    if (fnName === "pow") {
      if (args.length !== 2 || !isNumDim(args[0]!.dim) || !isNumDim(args[1]!.dim)) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: dimNum }
    }
    if (fnName === "log") {
      if ((args.length !== 1 && args.length !== 2) || !isNumDim(args[0]!.dim)) return undefined
      if (args.length === 2 && !isNumDim(args[1]!.dim)) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: dimNum }
    }
    if (fnName === "sin" || fnName === "cos" || fnName === "tan") {
      if (args.length !== 1 || (!isNumDim(args[0]!.dim) && !isAngDim(args[0]!.dim))) return undefined
      return {
        ast: { _tag: "v4fn", name: fnName, strategy: undefined, argIsAngle: isAngDim(args[0]!.dim), args: astArgs },
        dim: dimNum
      }
    }
    if (fnName === "asin" || fnName === "acos" || fnName === "atan") {
      if (args.length !== 1 || !isNumDim(args[0]!.dim)) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: dimAng }
    }
    if (fnName === "atan2") {
      if (args.length !== 2 || !sameDim(args[0]!.dim, args[1]!.dim)) return undefined
      return { ast: { _tag: "v4fn", name: fnName, strategy: undefined, args: astArgs }, dim: dimAng }
    }
    return undefined
  }
  const parseExpr = (depth: number): ParsedNode | undefined => {
    if (depth > 64) return undefined
    let left: ParsedNode | undefined = parseTerm(depth)
    if (left === undefined) return undefined
    while (pos < n) {
      const saved = pos
      const sawWsBefore = skipSep()
      if (pos >= n || (expr[pos] !== "+" && expr[pos] !== "-")) {
        pos = saved
        break
      }
      // CSS math functions require actual whitespace (not just comments) on both sides of binary + and -
      if (!sawWsBefore) return undefined
      const op: "+" | "-" = expr[pos] === "+" ? "+" : "-"
      pos++
      const sawWsAfter = skipSep()
      if (!sawWsAfter) return undefined
      const right = parseTerm(depth)
      if (right === undefined || !sameDim(left.dim, right.dim)) return undefined
      left = { ast: { _tag: "bin", op, left: left.ast, right: right.ast }, dim: left.dim }
    }
    return left
  }
  const parseTerm = (depth: number): ParsedNode | undefined => {
    let left: ParsedNode | undefined = parseFactor(depth)
    if (left === undefined) return undefined
    while (pos < n) {
      const saved = pos
      skipSep()
      if (pos >= n || (expr[pos] !== "*" && expr[pos] !== "/")) {
        pos = saved
        break
      }
      const op: "*" | "/" = expr[pos] === "*" ? "*" : "/"
      pos++
      const right = parseFactor(depth)
      if (right === undefined) return undefined
      const nextDim: Dim = op === "*"
        ? {
          len: left.dim.len + right.dim.len,
          ang: left.dim.ang + right.dim.ang,
          time: left.dim.time + right.dim.time,
          freq: left.dim.freq + right.dim.freq,
          res: left.dim.res + right.dim.res
        }
        : {
          len: left.dim.len - right.dim.len,
          ang: left.dim.ang - right.dim.ang,
          time: left.dim.time - right.dim.time,
          freq: left.dim.freq - right.dim.freq,
          res: left.dim.res - right.dim.res
        }
      left = { ast: { _tag: "bin", op, left: left.ast, right: right.ast }, dim: nextDim }
    }
    return left
  }
  const parseFactor = (depth: number): ParsedNode | undefined => {
    if (depth > 64) return undefined
    skipSep()
    if (pos >= n) return undefined
    const fnPeek = readCssIdent(expr, pos)
    if (fnPeek !== undefined) {
      const fnLower = Str.toLowerCase(fnPeek.ident)
      if (fnPeek.end < n && expr[fnPeek.end] === "(") {
        if (cssV4MathFns.has(fnLower)) return parseMathFn(depth)
        return undefined
      }
      if (
        fnLower === "pi" || fnLower === "e" || fnLower === "infinity" || fnLower === "-infinity" || fnLower === "nan"
      ) {
        pos = fnPeek.end
        hasFloatNode = true
        const val = fnLower === "pi"
          ? Math.PI
          : fnLower === "e"
          ? Math.E
          : fnLower === "infinity"
          ? Infinity
          : fnLower === "-infinity"
          ? -Infinity
          : NaN
        return { ast: { _tag: "flt", value: val }, dim: dimNum }
      }
      return undefined
    }
    if (expr[pos] === "(") {
      pos++
      const inner = parseExpr(depth + 1)
      skipSep()
      if (inner === undefined || expr[pos] !== ")") return undefined
      pos++
      return inner
    }
    const rest = Str.slice(pos)(expr)
    const numMatch = /^([+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?)/i.exec(rest)
    if (numMatch === null) return undefined
    pos += numMatch[0].length
    const rat = parseDecimalRat(numMatch[1]!, false)
    if (rat === undefined) return undefined
    const isNegZero = rat[0] === 0n && Str.startsWith("-")(numMatch[1]!)
    if (pos < n && expr[pos] === "%") {
      pos++
      const r = reduceRat(rat[0], rat[1])
      if (r === undefined) return undefined
      if (r[0] !== 0n) relUnits.add("%")
      return {
        ast: { _tag: "len", rat: r, unit: r[0] === 0n ? undefined : "%", ...(isNegZero ? { negZero: true } : {}) },
        dim: dimLen
      }
    }
    let rawUnit: string | undefined
    if (pos < n && (/[a-zA-Z_-]/.test(expr[pos]!) || expr[pos] === "\\")) {
      const unitId = readCssIdent(expr, pos)
      if (unitId === undefined) return undefined
      rawUnit = unitId.ident
      pos = unitId.end
    }
    if (rawUnit === undefined) {
      const r = reduceRat(rat[0], rat[1])
      if (r === undefined) return undefined
      return { ast: { _tag: "num", rat: r, ...(isNegZero ? { negZero: true } : {}) }, dim: dimNum }
    }
    const unit = Str.toLowerCase(rawUnit)
    if ((unit === "em" || unit === "rem") && emRat !== undefined) {
      const r = reduceRat(rat[0] * emRat[0], rat[1] * emRat[1])
      if (r === undefined) return undefined
      const negZeroEm = r[0] === 0n && Str.startsWith("-")(numMatch[1]!)
      return { ast: { _tag: "len", rat: r, unit: undefined, ...(negZeroEm ? { negZero: true } : {}) }, dim: dimLen }
    }
    if (cssRelativeLengthUnits.has(unit)) {
      const r = reduceRat(rat[0], rat[1])
      if (r === undefined) return undefined
      if (r[0] !== 0n) relUnits.add(unit)
      return {
        ast: { _tag: "len", rat: r, unit: r[0] === 0n ? undefined : unit, ...(isNegZero ? { negZero: true } : {}) },
        dim: dimLen
      }
    }
    const uRat = cssUnitToPtRat(unit)
    if (uRat !== undefined) {
      const r = reduceRat(rat[0] * uRat[0], rat[1] * uRat[1])
      if (r === undefined) return undefined
      return { ast: { _tag: "len", rat: r, unit: undefined, ...(isNegZero ? { negZero: true } : {}) }, dim: dimLen }
    }
    const fv = Number(numMatch[1]!)
    if (unit === "deg" || unit === "rad" || unit === "grad" || unit === "turn") {
      hasFloatNode = true
      const deg = unit === "deg"
        ? fv
        : unit === "grad"
        ? fv * 0.9
        : unit === "turn"
        ? fv * 360
        : (fv * 180) / Math.PI
      return { ast: { _tag: "flt", value: deg }, dim: dimAng }
    }
    if (unit === "s" || unit === "ms") {
      hasFloatNode = true
      return { ast: { _tag: "flt", value: unit === "s" ? fv : fv / 1000 }, dim: dimTime }
    }
    if (unit === "hz" || unit === "khz") {
      hasFloatNode = true
      return { ast: { _tag: "flt", value: unit === "hz" ? fv : fv * 1000 }, dim: dimFreq }
    }
    if (unit === "dpi" || unit === "dpcm" || unit === "dppx" || unit === "x") {
      hasFloatNode = true
      const dppx = unit === "dpi" ? fv / 96 : unit === "dpcm" ? (fv * 2.54) / 96 : fv
      return { ast: { _tag: "flt", value: dppx }, dim: dimRes }
    }
    return undefined
  }
  const addRat = (a: Rat, b: Rat): Rat | undefined => reduceRat(a[0] * b[1] + b[0] * a[1], a[1] * b[1])
  const subRat = (a: Rat, b: Rat): Rat | undefined => reduceRat(a[0] * b[1] - b[0] * a[1], a[1] * b[1])
  const mulRat = (a: Rat, b: Rat): Rat | undefined => reduceRat(a[0] * b[0], a[1] * b[1])
  const divRat = (a: Rat, b: Rat): Rat | undefined => (b[0] === 0n ? undefined : reduceRat(a[0] * b[1], a[1] * b[0]))
  const ratToSignedNumber = (r: Rat): number => r[0] < 0n ? -ratToNumber(-r[0], r[1]) : ratToNumber(r[0], r[1])
  const floorDivBig = (p: bigint, q: bigint): bigint => (p >= 0n ? p / q : -((-p + q - 1n) / q))
  const ceilDivBig = (p: bigint, q: bigint): bigint => (p >= 0n ? (p + q - 1n) / q : -((-p) / q))
  const roundNearestBig = (p: bigint, q: bigint): bigint => {
    const fl = floorDivBig(p, q)
    const rem = p - fl * q
    return rem * 2n >= q ? fl + 1n : fl
  }
  const irootExact = (v: bigint, q: bigint): bigint | undefined => {
    if (q <= 0n || v < 0n) return undefined
    if (q === 1n || v < 2n) return v
    const bits = v.toString(2).length
    if (q > BigInt(bits)) return undefined
    const shift = Math.ceil(bits / Number(q))
    let lo = 1n
    let hi = 1n << BigInt(shift)
    while (lo <= hi) {
      const mid = (lo + hi) >> 1n
      const p = mid ** q
      if (p === v) return mid
      if (p < v) lo = mid + 1n
      else hi = mid - 1n
    }
    return undefined
  }
  const exactLogRat = (a: Rat, b: Rat): Rat | undefined => {
    if (a[0] <= 0n || b[0] <= 0n || (b[0] === 1n && b[1] === 1n)) return undefined
    if (a[0] === 1n && a[1] === 1n) return [0n, 1n]
    const bGt1 = b[0] > b[1]
    const aGt1 = a[0] > a[1]
    let x: Rat = bGt1 ? b : [b[1], b[0]]
    let y: Rat = aGt1 ? a : [a[1], a[0]]
    // Track x = B^u1 * A^v1, y = B^u2 * A^v2 where B = x_0, A = y_0 (both > 1)
    let u1 = 1n
    let v1 = 0n
    let u2 = 0n
    let v2 = 1n
    const divPowerExact = (
      big: Rat,
      small: Rat
    ): { readonly rem: Rat; readonly count: bigint } | undefined => {
      if (big[0] % small[0] !== 0n || big[1] % small[1] !== 0n) return undefined
      const pows: Array<readonly [Rat, bigint]> = [[small, 1n]]
      while (true) {
        const prev = pows[pows.length - 1]!
        const sqN = prev[0][0] * prev[0][0]
        const sqD = prev[0][1] * prev[0][1]
        if (sqN > big[0] || sqD > big[1]) break
        pows.push([[sqN, sqD], prev[1] * 2n])
      }
      let rem: Rat = big
      let count = 0n
      for (let pi = pows.length - 1; pi >= 0; pi--) {
        const [pk, mult] = pows[pi]!
        if (rem[0] >= pk[0] && rem[1] >= pk[1] && rem[0] % pk[0] === 0n && rem[1] % pk[1] === 0n) {
          rem = [rem[0] / pk[0], rem[1] / pk[1]]
          count += mult
        }
      }
      return count > 0n ? { rem, count } : undefined
    }
    for (let step = 0; step < 256; step++) {
      if (x[0] === 1n && x[1] === 1n) {
        return reduceRat((bGt1 === aGt1 ? 1n : -1n) * u1, -v1)
      }
      if (y[0] === 1n && y[1] === 1n) {
        return reduceRat((bGt1 === aGt1 ? 1n : -1n) * u2, -v2)
      }
      const c = cmpRat(x, y)
      if (c === 0) {
        return reduceRat((bGt1 === aGt1 ? 1n : -1n) * (u1 - u2), v2 - v1)
      }
      if (c > 0) {
        const d = divPowerExact(x, y)
        if (d === undefined) return undefined
        x = d.rem
        u1 -= d.count * u2
        v1 -= d.count * v2
      } else {
        const d = divPowerExact(y, x)
        if (d === undefined) return undefined
        y = d.rem
        u2 -= d.count * u1
        v2 -= d.count * v1
      }
    }
    return undefined
  }
  const evalExactV4 = (
    name: string,
    strategy: string | undefined,
    args: ReadonlyArray<Rat>
  ): Rat | undefined => {
    const a = args[0]!
    if (name === "abs") return [a[0] < 0n ? -a[0] : a[0], a[1]]
    if (name === "sign") return a[0] > 0n ? [1n, 1n] : a[0] < 0n ? [-1n, 1n] : [0n, 1n]
    if (name === "sqrt") {
      if (a[0] < 0n) return undefined
      const sn = irootExact(a[0], 2n)
      const sd = irootExact(a[1], 2n)
      return sn !== undefined && sd !== undefined ? reduceRat(sn, sd) : undefined
    }
    if (name === "hypot") {
      let sum: Rat = [0n, 1n]
      for (const arg of args) {
        const sq = mulRat(arg, arg)
        if (sq === undefined) return undefined
        const next = addRat(sum, sq)
        if (next === undefined) return undefined
        sum = next
      }
      const sn = irootExact(sum[0], 2n)
      const sd = irootExact(sum[1], 2n)
      return sn !== undefined && sd !== undefined ? reduceRat(sn, sd) : undefined
    }
    if (name === "pow") {
      const b = args[1]!
      if (b[0] === 0n) return [1n, 1n]
      let baseN = a[0]
      let baseD = a[1]
      if (b[1] > 1n) {
        if (baseN < 0n) return undefined
        const rn = irootExact(baseN, b[1])
        const rd = irootExact(baseD, b[1])
        if (rn === undefined || rd === undefined) return undefined
        baseN = rn
        baseD = rd
      }
      const k = b[0]
      if (baseN === 0n) return k > 0n ? [0n, 1n] : undefined
      if (baseN === 1n && baseD === 1n) return [1n, 1n]
      if (baseN === -1n && baseD === 1n) return (k & 1n) === 0n ? [1n, 1n] : [-1n, 1n]
      const absK = k < 0n ? -k : k
      const maxBits = Math.max((baseN < 0n ? -baseN : baseN).toString(2).length, baseD.toString(2).length)
      if (absK * BigInt(maxBits) > 65536n) return undefined
      if (k > 0n) return reduceRat(baseN ** k, baseD ** k)
      return reduceRat(baseD ** absK, baseN ** absK)
    }
    if (name === "log" && args.length === 2) {
      return exactLogRat(a, args[1]!)
    }
    if (name === "round" || name === "mod" || name === "rem") {
      const b: Rat = args[1] ?? [1n, 1n]
      if (b[0] === 0n) return undefined
      if (name === "round") {
        const absB: Rat = [b[0] < 0n ? -b[0] : b[0], b[1]]
        const p = a[0] * absB[1]
        const q = a[1] * absB[0]
        const k = strategy === "up"
          ? ceilDivBig(p, q)
          : strategy === "down"
          ? floorDivBig(p, q)
          : strategy === "to-zero"
          ? p / q
          : roundNearestBig(p, q)
        return mulRat([k, 1n], absB)
      }
      let p = a[0] * b[1]
      let q = a[1] * b[0]
      if (q < 0n) {
        p = -p
        q = -q
      }
      const k = name === "rem" ? p / q : floorDivBig(p, q)
      const kb = mulRat([k, 1n], b)
      return kb === undefined ? undefined : subRat(a, kb)
    }
    return undefined
  }
  const trigDeg = (fn: "sin" | "cos" | "tan", deg: number): number => {
    if (!Number.isFinite(deg)) return NaN
    const d = deg % 360
    if (d === 0 || d === 180 || d === -180) return fn === "cos" ? (d === 0 ? 1 : -1) : d === 0 ? d : 0
    if (d === 90 || d === -270) return fn === "sin" ? 1 : fn === "cos" ? 0 : Infinity
    if (d === -90 || d === 270) return fn === "sin" ? -1 : fn === "cos" ? 0 : -Infinity
    if (fn === "sin") {
      if (d === 30 || d === 150 || d === -210 || d === -330) return 0.5
      if (d === -30 || d === -150 || d === 210 || d === 330) return -0.5
    } else if (fn === "cos") {
      if (d === 60 || d === -60 || d === 300 || d === -300) return 0.5
      if (d === 120 || d === -120 || d === 240 || d === -240) return -0.5
    } else {
      if (d === 45 || d === 225 || d === -135 || d === -315) return 1
      if (d === -45 || d === 135 || d === 315 || d === -225) return -1
    }
    const rad = (d * Math.PI) / 180
    return fn === "sin" ? Math.sin(rad) : fn === "cos" ? Math.cos(rad) : Math.tan(rad)
  }
  const evalFloatMemo = new Map<MathAst, number>()
  const evalConstMemo = new Map<MathAst, Rat | undefined>()
  const evalFloatChild = (child: MathAst): number => {
    const ec = evalConst(child)
    if (ec !== undefined) {
      if (ec[0] === 0n) {
        const fc = evalFloat(child)
        return Object.is(fc, -0) ? -0 : 0
      }
      return ratToSignedNumber(ec)
    }
    return evalFloat(child)
  }
  const evalFloat = (node: MathAst): number => {
    const cached = evalFloatMemo.get(node)
    if (cached !== undefined) return cached
    const res = evalFloatUncached(node)
    evalFloatMemo.set(node, res)
    return res
  }
  const ratLog2 = (r: Rat): number => {
    const exp2 = r[0].toString(2).length - r[1].toString(2).length
    const shift = 54 - exp2
    const scaled = shift >= 0 ? (r[0] << BigInt(shift)) / r[1] : r[0] / (r[1] << BigInt(-shift))
    const mant = Number(scaled) * Math.pow(2, -54)
    return Math.log2(mant) + exp2
  }
  const ratLn = (r: Rat): number => {
    const diff = r[0] - r[1]
    if (diff === 0n) return 0
    const absDiff = diff < 0n ? -diff : diff
    if (absDiff * 2n < r[1]) {
      const delta = diff < 0n ? -ratToNumber(absDiff, r[1]) : ratToNumber(absDiff, r[1])
      return Math.log1p(delta)
    }
    return ratLog2(r) * Math.LN2
  }
  const exactSign = (node: MathAst): -1 | 0 | 1 | undefined => {
    const ec = evalConst(node)
    if (ec !== undefined) return ec[0] > 0n ? 1 : ec[0] < 0n ? -1 : 0
    if (node._tag === "bin") {
      const sl = exactSign(node.left)
      const sr = exactSign(node.right)
      if (node.op === "*" || node.op === "/") {
        if (sl !== undefined && sr !== undefined && sl !== 0 && sr !== 0) return (sl * sr) as -1 | 1
        return undefined
      }
      const effR: -1 | 0 | 1 | undefined = node.op === "+" ? sr : sr === undefined ? undefined : (-sr as -1 | 0 | 1)
      if (sl === effR && sl !== undefined) return sl
      if (sl === 0 && effR !== undefined) return effR
      if (effR === 0 && sl !== undefined) return sl
      const lmBin = evalLogMag(node)
      if (lmBin !== undefined) return lmBin.sign
      return isLogMagZero(node, undefined) ? 0 : undefined
    }
    if (node._tag === "fn") {
      let hasPos = false
      let hasZero = false
      let hasNeg = false
      let allKnown = true
      for (const a of node.args) {
        if (Number.isNaN(evalFloatChild(a))) return undefined
        const s = exactSign(a)
        if (s === 1) hasPos = true
        else if (s === 0) hasZero = true
        else if (s === -1) hasNeg = true
        else allKnown = false
      }
      if (node.name === "max") {
        if (hasPos) return 1
        if (allKnown) return hasZero ? 0 : hasNeg ? -1 : undefined
      } else {
        if (hasNeg) return -1
        if (allKnown) return hasZero ? 0 : hasPos ? 1 : undefined
      }
      return undefined
    }
    if (node._tag === "clamp") {
      if (
        Number.isNaN(evalFloatChild(node.val)) ||
        (node.min !== undefined && Number.isNaN(evalFloatChild(node.min))) ||
        (node.max !== undefined && Number.isNaN(evalFloatChild(node.max)))
      ) return undefined
      let s = exactSign(node.val)
      if (node.max !== undefined) {
        const smax = exactSign(node.max)
        if (smax === -1) s = -1
        else if (smax === 0 && s === 1) s = 0
      }
      if (node.min !== undefined) {
        const smin = exactSign(node.min)
        if (smin === 1) s = 1
        else if (smin === 0 && s === -1) s = 0
      }
      return s
    }
    if (node._tag === "v4fn") {
      if (node.name === "abs") {
        const s = exactSign(node.args[0]!)
        return s === undefined ? undefined : s === 0 ? 0 : 1
      }
      if (node.name === "exp") {
        const fv = evalFloatChild(node.args[0]!)
        return Number.isNaN(fv) ? undefined : fv === -Infinity ? 0 : 1
      }
      if (node.name === "sqrt") {
        const s = exactSign(node.args[0]!)
        return s === 1 ? 1 : s === 0 ? 0 : undefined
      }
      if (node.name === "hypot") {
        let anyNonZero = false
        for (const ha of node.args) {
          const s = exactSign(ha)
          if (s === undefined) {
            const fv = evalFloatChild(ha)
            if (Number.isNaN(fv)) return undefined
            if (fv !== 0) anyNonZero = true
          } else if (s !== 0) {
            anyNonZero = true
          }
        }
        return anyNonZero ? 1 : 0
      }
      if (node.name === "pow") {
        const sa = exactSign(node.args[0]!)
        const eb = evalConst(node.args[1]!)
        const fv1 = evalFloatChild(node.args[1]!)
        if (Number.isNaN(fv1)) return undefined
        if (sa !== undefined && sa !== 0 && Number.isFinite(fv1)) {
          if (sa > 0) return 1
          if (eb !== undefined) {
            if (eb[1] !== 1n) return undefined
            return (eb[0] & 1n) === 1n ? -1 : 1
          }
        }
        return undefined
      }
      if (node.name === "round") {
        const lmRound = evalLogMag(node)
        return lmRound !== undefined ? lmRound.sign : undefined
      }
      if (node.name === "mod" || node.name === "rem") {
        const fb = evalFloatChild(node.args[1]!)
        if (Number.isFinite(fb) && fb !== 0) {
          const fa = evalFloatChild(node.args[0]!)
          if (fa === 0) {
            const sa = exactSign(node.args[0]!)
            if (sa !== undefined && sa !== 0) {
              return node.name === "rem" ? sa : fb > 0 ? 1 : -1
            }
          }
        }
        const lmMod = evalLogMag(node)
        if (lmMod !== undefined) return lmMod.sign
        const lmA = evalLogMag(node.args[0]!)
        const lmB = evalLogMag(node.args[1]!)
        if (
          lmA !== undefined && lmB !== undefined && lmA.scaleRat !== undefined && lmB.scaleRat !== undefined &&
          lmA.expRat !== undefined && lmB.expRat !== undefined
        ) {
          const dRat = subRat(lmA.expRat, lmB.expRat)
          if (dRat !== undefined && dRat[0] !== 0n) {
            return node.name === "rem" ? lmA.sign : lmB.sign
          }
        }
        return undefined
      }
      if (node.name === "log") {
        const ea = evalConst(node.args[0]!)
        if (ea !== undefined && ea[0] > 0n) {
          if (ea[0] === ea[1]) return 0
          const sA: -1 | 1 = ea[0] > ea[1] ? 1 : -1
          if (node.args[1] === undefined) return sA
          const eb = evalConst(node.args[1]!)
          if (eb !== undefined && eb[0] > 0n && eb[0] !== eb[1]) {
            const sB: -1 | 1 = eb[0] > eb[1] ? 1 : -1
            return (sA * sB) as -1 | 1
          }
        }
        return undefined
      }
    }
    const lm = evalLogMag(node)
    return lm !== undefined ? lm.sign : undefined
  }
  type LogMag = {
    readonly logMag: number
    readonly sign: -1 | 1
    readonly scaleRat?: Rat
    readonly expPart?: number
    readonly expRat?: Rat
  }
  const zeroRat: Rat = [0n, 1n]
  const sameExp = (a: LogMag, b: LogMag): boolean => {
    if (a.expRat !== undefined && b.expRat !== undefined) return a.expRat[0] * b.expRat[1] === b.expRat[0] * a.expRat[1]
    return a.expPart !== undefined && a.expPart === b.expPart
  }
  const makeRatLogMag = (scaleRat: Rat, expPart: number, expRat?: Rat): LogMag | undefined => {
    if (scaleRat[0] === 0n || !Number.isFinite(expPart)) return undefined
    const neg = scaleRat[0] < 0n
    const absR: Rat = [neg ? -scaleRat[0] : scaleRat[0], scaleRat[1]]
    const logMag = ratLn(absR) + expPart
    if (!Number.isFinite(logMag)) return undefined
    return expRat !== undefined
      ? { logMag, sign: neg ? -1 : 1, scaleRat, expPart, expRat }
      : { logMag, sign: neg ? -1 : 1, scaleRat, expPart }
  }
  const cmpLogMag = (a: LogMag, b: LogMag): number =>
    a.sign !== b.sign
      ? (a.sign > b.sign ? 1 : -1)
      : a.logMag === b.logMag
      ? 0
      : a.logMag > b.logMag
      ? a.sign
      : -a.sign
  const evalLogMagRatio = (a: LogMag, b: LogMag): number => {
    if (a.scaleRat !== undefined && b.scaleRat !== undefined && sameExp(a, b)) {
      const q = divRat(a.scaleRat, b.scaleRat)
      if (q !== undefined) return ratToSignedNumber(q)
    }
    return a.sign * b.sign * Math.exp(a.logMag - b.logMag)
  }
  // CSS Values 4 math precision bounds (intentional limits):
  // - Exact rational arithmetic is used for rational subexpressions (up to 65,536-bit numerators/denominators).
  // - High-precision exponential ratio remainders (`evalExpRatioFrac`) are bounded to `|d| >= 1e-100` and
  //   `<= 65,536` working bits (~60x wider than IEEE-754 double's `exp(±709)` range) to prevent unbounded work.
  // - All other transcendental/floating-point operations use IEEE-754 double precision (matching browsers),
  //   with log-magnitude tracking for overflow/underflow.
  const floatMod = (a: number, b: number): number => {
    const rem = a % b
    if (rem === 0) return b < 0 ? -0 : 0
    return (rem < 0) !== (b < 0) ? rem + b : rem
  }
  const evalExpRatioFrac = (scaleA: Rat, scaleB: Rat, dNum: bigint, dDen: bigint): number | undefined => {
    if (dNum === 0n || dDen === 0n) return undefined
    const negD = (dNum < 0n) !== (dDen < 0n)
    const absDNum = dNum < 0n ? -dNum : dNum
    const absDDen = dDen < 0n ? -dDen : dDen
    const absD = ratToSignedNumber([absDNum, absDDen])
    if (!Number.isFinite(absD) || absD < 1e-100) return undefined
    const num = (scaleA[0] < 0n ? -scaleA[0] : scaleA[0]) * scaleB[1]
    const den = scaleA[1] * (scaleB[0] < 0n ? -scaleB[0] : scaleB[0])
    if (num === 0n || den === 0n) return undefined
    const ratioBits = Math.max(0, num.toString(2).length - den.toString(2).length)
    const smallBits = absD < 1 ? Math.ceil(-Math.log2(absD)) : 0
    const intBits = Math.ceil(absD / Math.LN2) + ratioBits + smallBits + 64
    const k = Math.max(
      1,
      Math.ceil(Math.log2(absD)) + Num.clamp({ minimum: 16, maximum: 256 })(Math.floor(Math.sqrt(intBits)))
    )
    const sNum = intBits + k + 64
    if (sNum > 65536) return undefined
    const S = BigInt(sNum)
    const one = 1n << S
    const shiftT = S - BigInt(k)
    const t = shiftT >= 0n ? (absDNum << shiftT) / absDDen : absDNum / (absDDen << -shiftT)
    if (t === 0n) return undefined
    let sum = one
    let term = one
    for (let n = 1n;; n++) {
      term = ((term * t) >> S) / n
      if (term === 0n) break
      sum += term
    }
    for (let i = 0; i < k; i++) {
      sum = (sum * sum) >> S
    }
    const prod = !negD ? (sum * num) / den : (num << (2n * S)) / (den * sum)
    const fracBig = prod & (one - 1n)
    if (fracBig === 0n) return 0
    const fBits = fracBig.toString(2).length
    const shift = fBits - 53
    const mant = shift > 0 ? Number(fracBig >> BigInt(shift)) : Number(fracBig)
    const exp2 = (shift > 0 ? shift : 0) - sNum
    return mant * Math.pow(2, exp2)
  }
  const isLogMagZero = (node: MathAst, lm: LogMag | undefined): boolean => {
    if (lm !== undefined) return false
    const ec = evalConst(node)
    return ec !== undefined ? ec[0] === 0n : evalFloatChild(node) === 0
  }
  const evalLogMag = (node: MathAst): LogMag | undefined => {
    if (!containsFloat(node)) {
      const ec = evalConst(node)
      if (ec !== undefined) return makeRatLogMag(ec, 0, zeroRat)
    }
    if (node._tag === "bin") {
      if (node.op === "*" || node.op === "/") {
        const l = evalLogMag(node.left)
        const r = evalLogMag(node.right)
        if (l === undefined || r === undefined) return undefined
        if (
          l.scaleRat !== undefined && r.scaleRat !== undefined && l.expPart !== undefined && r.expPart !== undefined
        ) {
          const sr = node.op === "*" ? mulRat(l.scaleRat, r.scaleRat) : divRat(l.scaleRat, r.scaleRat)
          if (sr !== undefined) {
            const er = l.expRat !== undefined && r.expRat !== undefined
              ? (node.op === "*" ? addRat(l.expRat, r.expRat) : subRat(l.expRat, r.expRat))
              : undefined
            const res = makeRatLogMag(sr, node.op === "*" ? l.expPart + r.expPart : l.expPart - r.expPart, er)
            if (res !== undefined) return res
          }
        }
        const lm = node.op === "*" ? l.logMag + r.logMag : l.logMag - r.logMag
        if (!Number.isFinite(lm)) return undefined
        return { logMag: lm, sign: (l.sign * r.sign) as -1 | 1 }
      }
      const l = evalLogMag(node.left)
      const r = evalLogMag(node.right)
      if (isLogMagZero(node.left, l)) {
        if (r === undefined) return undefined
        if (node.op === "+") return r
        return r.scaleRat !== undefined && r.expPart !== undefined
          ? makeRatLogMag([-r.scaleRat[0], r.scaleRat[1]], r.expPart, r.expRat)
          : { logMag: r.logMag, sign: -r.sign as -1 | 1 }
      }
      if (isLogMagZero(node.right, r)) return l
      if (l === undefined || r === undefined) return undefined
      if (l.scaleRat !== undefined && r.scaleRat !== undefined && l.expPart !== undefined && sameExp(l, r)) {
        const sr = node.op === "+" ? addRat(l.scaleRat, r.scaleRat) : subRat(l.scaleRat, r.scaleRat)
        if (sr !== undefined) return makeRatLogMag(sr, l.expPart, l.expRat ?? r.expRat)
      }
      const rSign: -1 | 1 = node.op === "+" ? r.sign : (-r.sign as -1 | 1)
      if (l.sign === rSign) {
        const hi = Math.max(l.logMag, r.logMag)
        const lo = Math.min(l.logMag, r.logMag)
        return { logMag: hi + Math.log1p(Math.exp(lo - hi)), sign: l.sign }
      }
      if (l.logMag === r.logMag) return undefined
      if (l.logMag > r.logMag) {
        return { logMag: l.logMag + Math.log1p(-Math.exp(r.logMag - l.logMag)), sign: l.sign }
      }
      return { logMag: r.logMag + Math.log1p(-Math.exp(l.logMag - r.logMag)), sign: rSign }
    }
    if (node._tag === "fn") {
      let best: LogMag | undefined
      let hasZero = false
      for (const a of node.args) {
        const lm = evalLogMag(a)
        if (isLogMagZero(a, lm)) {
          hasZero = true
          continue
        }
        if (lm === undefined) return undefined
        if (best === undefined) {
          best = lm
        } else {
          const c = cmpLogMag(lm, best)
          if (node.name === "min" ? c < 0 : c > 0) best = lm
        }
      }
      if (best === undefined) return undefined
      if (hasZero && (node.name === "max" ? best.sign < 0 : best.sign > 0)) return undefined
      return best
    }
    if (node._tag === "clamp") {
      const lmVal = evalLogMag(node.val)
      let cur: LogMag | "zero" | undefined = isLogMagZero(node.val, lmVal) ? "zero" : lmVal
      if (cur === undefined) return undefined
      if (node.max !== undefined) {
        const hi = evalLogMag(node.max)
        if (isLogMagZero(node.max, hi)) {
          if (cur !== "zero" && cur.sign > 0) cur = "zero"
        } else if (hi === undefined) {
          if (evalFloatChild(node.max) !== Infinity) return undefined
        } else if (cur === "zero") {
          if (hi.sign < 0) cur = hi
        } else if (cmpLogMag(hi, cur) < 0) {
          cur = hi
        }
      }
      if (node.min !== undefined) {
        const lo = evalLogMag(node.min)
        if (isLogMagZero(node.min, lo)) {
          if (cur !== "zero" && cur.sign < 0) cur = "zero"
        } else if (lo === undefined) {
          if (evalFloatChild(node.min) !== -Infinity) return undefined
        } else if (cur === "zero") {
          if (lo.sign > 0) cur = lo
        } else if (cmpLogMag(lo, cur) > 0) {
          cur = lo
        }
      }
      return cur === "zero" ? undefined : cur
    }
    if (node._tag === "v4fn") {
      if (node.name === "exp") {
        const er = evalConst(node.args[0]!)
        const fv = er !== undefined ? ratToSignedNumber(er) : evalFloatChild(node.args[0]!)
        if (!Number.isFinite(fv)) return undefined
        return er !== undefined
          ? { logMag: fv, sign: 1, scaleRat: [1n, 1n], expPart: fv, expRat: er }
          : { logMag: fv, sign: 1, scaleRat: [1n, 1n], expPart: fv }
      }
      if (node.name === "abs") {
        const inner = evalLogMag(node.args[0]!)
        if (inner === undefined) return undefined
        return inner.scaleRat !== undefined && inner.expPart !== undefined
          ? makeRatLogMag(
            [inner.scaleRat[0] < 0n ? -inner.scaleRat[0] : inner.scaleRat[0], inner.scaleRat[1]],
            inner.expPart,
            inner.expRat
          )
          : { logMag: inner.logMag, sign: 1 }
      }
      if (node.name === "sqrt") {
        const inner = evalLogMag(node.args[0]!)
        if (inner === undefined || inner.sign <= 0) return undefined
        if (inner.scaleRat !== undefined && inner.expPart !== undefined) {
          const sr = evalExactV4("sqrt", undefined, [inner.scaleRat])
          if (sr !== undefined) {
            const er = inner.expRat !== undefined ? mulRat(inner.expRat, [1n, 2n]) : undefined
            const res = makeRatLogMag(sr, inner.expPart * 0.5, er)
            if (res !== undefined) return res
          }
        }
        return { logMag: inner.logMag * 0.5, sign: 1 }
      }
      if (node.name === "hypot") {
        const lms: Array<number> = []
        const rats: Array<Rat> = []
        let commonExp: number | undefined
        let commonExpRat: Rat | undefined
        let allSameExp = true
        for (const a of node.args) {
          const lm = evalLogMag(a)
          if (isLogMagZero(a, lm)) continue
          if (lm === undefined) return undefined
          lms.push(lm.logMag)
          if (allSameExp && lm.scaleRat !== undefined && lm.expPart !== undefined) {
            if (commonExp === undefined) {
              commonExp = lm.expPart
              commonExpRat = lm.expRat
            } else if (
              commonExpRat !== undefined && lm.expRat !== undefined
                ? commonExpRat[0] * lm.expRat[1] !== lm.expRat[0] * commonExpRat[1]
                : commonExp !== lm.expPart
            ) {
              allSameExp = false
            }
            rats.push(lm.scaleRat)
          } else {
            allSameExp = false
          }
        }
        if (lms.length === 0) return undefined
        if (allSameExp && commonExp !== undefined && rats.length > 0) {
          const sr = evalExactV4("hypot", undefined, rats)
          if (sr !== undefined) {
            const res = makeRatLogMag(sr, commonExp, commonExpRat)
            if (res !== undefined) return res
          }
        }
        let maxLm = lms[0]!
        for (let i = 1; i < lms.length; i++) {
          if (lms[i]! > maxLm) maxLm = lms[i]!
        }
        let sumExp = 0
        for (const lm of lms) {
          sumExp += Math.exp(2 * (lm - maxLm))
        }
        return { logMag: maxLm + 0.5 * Math.log(sumExp), sign: 1 }
      }
      if (node.name === "pow") {
        const base = evalLogMag(node.args[0]!)
        const expV = evalFloatChild(node.args[1]!)
        if (base === undefined || !Number.isFinite(expV)) return undefined
        const eb = evalConst(node.args[1]!)
        if (base.scaleRat !== undefined && base.expPart !== undefined && eb !== undefined) {
          const sr = evalExactV4("pow", undefined, [base.scaleRat, eb])
          if (sr !== undefined) {
            const er = base.expRat !== undefined ? mulRat(base.expRat, eb) : undefined
            const res = makeRatLogMag(sr, base.expPart * expV, er)
            if (res !== undefined) return res
          }
        }
        if (base.sign < 0) {
          if (eb !== undefined ? eb[1] !== 1n : !Number.isInteger(expV)) return undefined
          const isOdd = eb !== undefined ? (eb[0] & 1n) === 1n : Math.abs(expV % 2) === 1
          return { logMag: base.logMag * expV, sign: isOdd ? -1 : 1 }
        }
        return { logMag: base.logMag * expV, sign: 1 }
      }
      if (node.name === "round") {
        const lmA = evalLogMag(node.args[0]!)
        const lmB: LogMag | undefined = node.args[1] !== undefined
          ? evalLogMag(node.args[1]!)
          : { logMag: 0, sign: 1, scaleRat: [1n, 1n], expPart: 0, expRat: zeroRat }
        if (lmA !== undefined && lmB !== undefined) {
          if (
            lmA.scaleRat !== undefined && lmB.scaleRat !== undefined && lmA.expPart !== undefined && sameExp(lmA, lmB)
          ) {
            const er = evalExactV4("round", node.strategy, [lmA.scaleRat, lmB.scaleRat])
            if (er !== undefined) return makeRatLogMag(er, lmA.expPart, lmA.expRat ?? lmB.expRat)
          }
          const diffLm = lmA.logMag - lmB.logMag
          if (diffLm < -50) {
            if (lmA.sign > 0 && node.strategy === "up") {
              if (lmB.scaleRat !== undefined && lmB.expPart !== undefined) {
                const absB: Rat = [lmB.scaleRat[0] < 0n ? -lmB.scaleRat[0] : lmB.scaleRat[0], lmB.scaleRat[1]]
                return makeRatLogMag(absB, lmB.expPart, lmB.expRat)
              }
              return { logMag: lmB.logMag, sign: 1 }
            }
            if (lmA.sign < 0 && node.strategy === "down") {
              if (lmB.scaleRat !== undefined && lmB.expPart !== undefined) {
                const negB: Rat = [lmB.scaleRat[0] > 0n ? -lmB.scaleRat[0] : lmB.scaleRat[0], lmB.scaleRat[1]]
                return makeRatLogMag(negB, lmB.expPart, lmB.expRat)
              }
              return { logMag: lmB.logMag, sign: -1 }
            }
            return undefined
          }
          if (diffLm >= 50) {
            return { logMag: lmA.logMag, sign: lmA.sign }
          }
          if (diffLm < 50) {
            const q = evalLogMagRatio(lmA, { ...lmB, sign: 1 })
            const rounded = node.strategy === "up"
              ? Math.ceil(q)
              : node.strategy === "down"
              ? Math.floor(q)
              : node.strategy === "to-zero"
              ? Math.trunc(q)
              : Math.round(q)
            if (rounded !== 0 && Number.isFinite(rounded)) {
              if (lmB.scaleRat !== undefined && lmB.expPart !== undefined && Number.isSafeInteger(rounded)) {
                const absB: Rat = [lmB.scaleRat[0] < 0n ? -lmB.scaleRat[0] : lmB.scaleRat[0], lmB.scaleRat[1]]
                const sr = mulRat([BigInt(rounded), 1n], absB)
                if (sr !== undefined) {
                  const res = makeRatLogMag(sr, lmB.expPart, lmB.expRat)
                  if (res !== undefined) return res
                }
              }
              return { logMag: lmB.logMag + Math.log(Math.abs(rounded)), sign: rounded > 0 ? 1 : -1 }
            }
          }
        }
        return undefined
      }
      if (node.name === "mod" || node.name === "rem") {
        const lmA = evalLogMag(node.args[0]!)
        const lmB = evalLogMag(node.args[1]!)
        if (lmA !== undefined && lmB !== undefined) {
          if (
            lmA.scaleRat !== undefined && lmB.scaleRat !== undefined && lmA.expPart !== undefined && sameExp(lmA, lmB)
          ) {
            const exactRem = evalExactV4(node.name, undefined, [lmA.scaleRat, lmB.scaleRat])
            if (exactRem !== undefined) return makeRatLogMag(exactRem, lmA.expPart, lmA.expRat ?? lmB.expRat)
          }
          if (lmA.logMag < lmB.logMag) {
            if (node.name === "rem" || lmA.sign === lmB.sign) return lmA
            return { logMag: lmB.logMag + Math.log1p(-Math.exp(lmA.logMag - lmB.logMag)), sign: lmB.sign }
          }
          if (
            lmA.scaleRat !== undefined && lmB.scaleRat !== undefined && lmA.expRat !== undefined &&
            lmB.expRat !== undefined
          ) {
            const dRat = subRat(lmA.expRat, lmB.expRat)
            if (dRat !== undefined && dRat[0] !== 0n) {
              const frac = evalExpRatioFrac(lmA.scaleRat, lmB.scaleRat, dRat[0], dRat[1])
              if (frac !== undefined && frac > 0) {
                if (node.name === "rem") {
                  return { logMag: lmB.logMag + Math.log(frac), sign: lmA.sign }
                }
                const m = lmA.sign === lmB.sign ? frac : 1 - frac
                return { logMag: lmB.logMag + Math.log(m), sign: lmB.sign }
              }
            }
          }
          const diffLm = lmA.logMag - lmB.logMag
          if (diffLm < 50) {
            const fa = evalFloatChild(node.args[0]!)
            const fb = evalFloatChild(node.args[1]!)
            if (
              (lmA.scaleRat === undefined || lmB.scaleRat === undefined) &&
              Number.isFinite(fa) && Number.isFinite(fb) &&
              Math.abs(fa) >= minNormal && Math.abs(fb) >= minNormal
            ) {
              const rf = node.name === "rem" ? fa % fb : floatMod(fa, fb)
              if (rf === 0 || !Number.isFinite(rf)) return undefined
              return { logMag: Math.log(Math.abs(rf)), sign: rf > 0 ? 1 : -1 }
            }
            const q = evalLogMagRatio(lmA, lmB)
            const sA = q * lmB.sign
            const sB = lmB.sign
            const r = node.name === "rem" ? sA % sB : sA - sB * Math.floor(q)
            if (r !== 0 && Number.isFinite(r)) {
              return { logMag: lmB.logMag + Math.log(Math.abs(r)), sign: r > 0 ? 1 : -1 }
            }
          }
        }
        return undefined
      }
    }
    return undefined
  }
  const minNormal = 2.2250738585072014e-308
  const evalFloatUncached = (node: MathAst): number => {
    if (node._tag === "num") return node.negZero === true ? -0 : ratToSignedNumber(node.rat)
    if (node._tag === "len") {
      return node.unit === undefined ? (node.negZero === true ? -0 : ratToSignedNumber(node.rat)) : 0
    }
    if (node._tag === "flt") return node.value
    if (node._tag === "bin") {
      const l = evalFloatChild(node.left)
      const r = evalFloatChild(node.right)
      const res = node.op === "+" ? l + r : node.op === "-" ? l - r : node.op === "*" ? l * r : l / r
      if (
        (node.op === "*" || node.op === "/") &&
        (!Number.isFinite(res) || Math.abs(res) < minNormal || !Number.isFinite(l) || Math.abs(l) < minNormal ||
          !Number.isFinite(r) || Math.abs(r) < minNormal)
      ) {
        const lm = evalLogMag(node)
        if (lm !== undefined) return lm.sign * Math.exp(lm.logMag)
      }
      return res
    }
    if (node._tag === "fn") {
      let best = evalFloatChild(node.args[0]!)
      for (let i = 1; i < node.args.length; i++) {
        const cur = evalFloatChild(node.args[i]!)
        best = node.name === "min" ? Math.min(best, cur) : Math.max(best, cur)
      }
      return best
    }
    if (node._tag === "v4fn") {
      if (
        node.name === "round" || node.name === "mod" || node.name === "rem" || node.name === "sign" ||
        node.name === "abs"
      ) {
        const exact = evalConst(node)
        if (exact !== undefined) {
          if (exact[0] === 0n && node.name !== "abs") {
            const fRef = evalFloatChild(node.name === "mod" ? node.args[1]! : node.args[0]!)
            if (node.name === "sign") return Object.is(fRef, -0) ? -0 : 0
            return fRef < 0 || Object.is(fRef, -0) ? -0 : 0
          }
          return ratToSignedNumber(exact)
        }
      }
      const vals = Arr.map(node.args, evalFloatChild)
      const v0 = vals[0]!
      const v1 = vals[1]
      switch (node.name) {
        case "hypot": {
          if (Arr.some(vals, Number.isNaN)) return NaN
          const h = Math.hypot(...vals)
          if (h < minNormal || !Number.isFinite(h) || Arr.some(vals, (v) => v !== 0 && Math.abs(v) < minNormal)) {
            const lm = evalLogMag(node)
            if (lm !== undefined) return Math.exp(lm.logMag)
          }
          return h
        }
        case "abs":
          return Math.abs(v0)
        case "sign": {
          if (v0 === 0) {
            const es = exactSign(node.args[0]!)
            if (es !== undefined && es !== 0) return es
            return v0
          }
          return Number.isNaN(v0) ? v0 : v0 > 0 ? 1 : -1
        }
        case "round": {
          const step = v1 ?? 1
          if (!Number.isNaN(v0) && !Number.isNaN(step)) {
            const extreme = step === 0 || Math.abs(v0) < minNormal || Math.abs(step) < minNormal ||
              !Number.isFinite(v0) || !Number.isFinite(step)
            const lmB: LogMag | undefined = node.args[1] !== undefined
              ? evalLogMag(node.args[1]!)
              : { logMag: 0, sign: 1, scaleRat: [1n, 1n], expPart: 0, expRat: zeroRat }
            if (lmB !== undefined) {
              const lmA = evalLogMag(node.args[0]!)
              if (extreme && lmA === undefined && v0 === 0) return Object.is(v0, -0) ? -0 : 0
              if (
                lmA !== undefined &&
                (extreme || (lmA.scaleRat !== undefined && lmB.scaleRat !== undefined && sameExp(lmA, lmB)))
              ) {
                if (lmA.logMag - lmB.logMag >= 50 && Number.isFinite(v0) && Math.abs(v0) >= minNormal) return v0
                const lmRes = evalLogMag(node)
                if (lmRes !== undefined) return lmRes.sign * Math.exp(lmRes.logMag)
                return lmA.sign < 0 ? -0 : 0
              }
            }
          }
          if (
            step === 0 || Number.isNaN(v0) || Number.isNaN(step) || (!Number.isFinite(v0) && !Number.isFinite(step))
          ) {
            return NaN
          }
          if (!Number.isFinite(v0)) return v0
          const es0 = v0 === 0 ? exactSign(node.args[0]!) : undefined
          const isNeg = es0 !== undefined && es0 !== 0 ? es0 < 0 : (v0 < 0 || Object.is(v0, -0))
          const absStep = Math.abs(step)
          if (!Number.isFinite(absStep)) {
            if (node.strategy === "up") return v0 > 0 || es0 === 1 ? Infinity : isNeg ? -0 : 0
            if (node.strategy === "down") return v0 < 0 || es0 === -1 ? -Infinity : isNeg ? -0 : 0
            return isNeg ? -0 : 0
          }
          if (v0 === 0 && es0 !== undefined && es0 !== 0) {
            if (es0 === 1) return node.strategy === "up" ? absStep : 0
            return node.strategy === "down" ? -absStep : -0
          }
          const q = v0 / absStep
          if (!Number.isFinite(q)) return v0
          if (q === 0 && v0 !== 0) {
            if (v0 > 0) return node.strategy === "up" ? absStep : 0
            return node.strategy === "down" ? -absStep : -0
          }
          const rounded = node.strategy === "up"
            ? Math.ceil(q)
            : node.strategy === "down"
            ? Math.floor(q)
            : node.strategy === "to-zero"
            ? Math.trunc(q)
            : Math.round(q)
          const res = rounded * absStep
          return res === 0 ? (isNeg ? -0 : 0) : res
        }
        case "mod": {
          const b = v1!
          if (!Number.isNaN(v0) && !Number.isNaN(b)) {
            const extreme = b === 0 || Math.abs(v0) < minNormal || Math.abs(b) < minNormal || !Number.isFinite(v0) ||
              !Number.isFinite(b) || Math.abs(v0 / b) > 1e6
            const lmB = evalLogMag(node.args[1]!)
            if (lmB !== undefined) {
              const lmA = evalLogMag(node.args[0]!)
              if (extreme && lmA === undefined && v0 === 0) return lmB.sign < 0 ? -0 : 0
              if (lmA !== undefined && (extreme || (lmA.scaleRat !== undefined && lmB.scaleRat !== undefined))) {
                const lm = evalLogMag(node)
                if (lm !== undefined) return lm.sign * Math.exp(lm.logMag)
                if (
                  lmA.scaleRat !== undefined && lmB.scaleRat !== undefined && lmA.expPart !== undefined &&
                  sameExp(lmA, lmB)
                ) {
                  const er = evalExactV4("mod", undefined, [lmA.scaleRat, lmB.scaleRat])
                  if (er !== undefined && er[0] === 0n) return lmB.sign < 0 ? -0 : 0
                }
                if (extreme && lmA.logMag >= lmB.logMag && lmA.logMag - lmB.logMag < 50) {
                  const q = evalLogMagRatio(lmA, lmB)
                  if (q === Math.floor(q)) return lmB.sign < 0 ? -0 : 0
                }
                if (Number.isFinite(v0) && (b === 0 || !Number.isFinite(v0 / b))) {
                  return lmB.sign < 0 ? -0 : 0
                }
              }
            }
          }
          if (b === 0 || Number.isNaN(v0) || Number.isNaN(b) || !Number.isFinite(v0)) return NaN
          if (!Number.isFinite(b)) {
            const sameSign = (v0 > 0 || Object.is(v0, 0)) ? b > 0 : b < 0
            return sameSign ? v0 : NaN
          }
          if (v0 === 0) {
            const es0 = exactSign(node.args[0]!)
            if (es0 !== undefined && es0 !== 0) {
              if ((es0 > 0) !== (b > 0)) return b
              return b < 0 ? -0 : 0
            }
          }
          return floatMod(v0, b)
        }
        case "rem": {
          const b = v1!
          if (!Number.isNaN(v0) && !Number.isNaN(b)) {
            const extreme = b === 0 || Math.abs(v0) < minNormal || Math.abs(b) < minNormal || !Number.isFinite(v0) ||
              !Number.isFinite(b) || Math.abs(v0 / b) > 1e6
            const lmB = evalLogMag(node.args[1]!)
            if (lmB !== undefined) {
              const lmA = evalLogMag(node.args[0]!)
              if (extreme && lmA === undefined && v0 === 0) return Object.is(v0, -0) ? -0 : 0
              if (lmA !== undefined && (extreme || (lmA.scaleRat !== undefined && lmB.scaleRat !== undefined))) {
                const lm = evalLogMag(node)
                if (lm !== undefined) return lm.sign * Math.exp(lm.logMag)
                if (
                  lmA.scaleRat !== undefined && lmB.scaleRat !== undefined && lmA.expPart !== undefined &&
                  sameExp(lmA, lmB)
                ) {
                  const er = evalExactV4("rem", undefined, [lmA.scaleRat, lmB.scaleRat])
                  if (er !== undefined && er[0] === 0n) return lmA.sign < 0 ? -0 : 0
                }
                if (extreme && lmA.logMag >= lmB.logMag && lmA.logMag - lmB.logMag < 50) {
                  const q = evalLogMagRatio(lmA, lmB)
                  if (Number.isInteger(q)) return lmA.sign < 0 ? -0 : 0
                }
                if (Number.isFinite(v0) && (b === 0 || !Number.isFinite(v0 / b))) {
                  return v0 < 0 || Object.is(v0, -0) ? -0 : 0
                }
              }
            }
          }
          return v0 % b
        }
        case "pow": {
          if (Number.isNaN(v0) || Number.isNaN(v1!)) return NaN
          const eb = evalConst(node.args[1]!)
          const expVal = v1! === 0 && eb !== undefined && eb[0] !== 0n
            ? (eb[0] > 0n ? Number.MIN_VALUE : -Number.MIN_VALUE)
            : v1!
          if (Number.isFinite(expVal)) {
            const ea = evalConst(node.args[0]!)
            if (ea !== undefined && ea[0] !== 0n) {
              const negBase = ea[0] < 0n
              const absR: Rat = [negBase ? -ea[0] : ea[0], ea[1]]
              const diff1 = absR[0] - absR[1]
              const absDiff1 = diff1 < 0n ? -diff1 : diff1
              const nearOne = diff1 !== 0n && absDiff1 * 2n < absR[1]
              if (Math.abs(v0) < minNormal || !Number.isFinite(v0) || nearOne) {
                if (negBase && (eb !== undefined ? eb[1] !== 1n : !Number.isInteger(expVal))) return NaN
                const isOdd = eb !== undefined ? (eb[0] & 1n) === 1n : Math.abs(expVal % 2) === 1
                const mag = nearOne ? Math.exp(ratLn(absR) * expVal) : Math.pow(2, ratLog2(absR) * expVal)
                return negBase && isOdd ? -mag : mag
              }
            }
          }
          if (v0 < 0 || Object.is(v0, -0)) {
            if (eb !== undefined) {
              const mag = Math.pow(Object.is(v0, -0) ? 0 : -v0, expVal)
              if (eb[1] !== 1n) return v0 < 0 && Number.isFinite(v0) ? NaN : mag
              return (eb[0] & 1n) === 1n ? -mag : mag
            }
          }
          return Math.pow(v0, expVal)
        }
        case "sqrt": {
          if (v0 < minNormal || !Number.isFinite(v0)) {
            const ea = evalConst(node.args[0]!)
            if (ea !== undefined && ea[0] > 0n) return Math.pow(2, ratLog2(ea) * 0.5)
          }
          return Math.sqrt(v0)
        }
        case "log": {
          const ea = evalConst(node.args[0]!)
          const eb = node.args[1] !== undefined ? evalConst(node.args[1]!) : undefined
          const lmB = node.args[1] !== undefined && eb === undefined && (v1! < minNormal || !Number.isFinite(v1!))
            ? evalLogMag(node.args[1]!)
            : undefined
          if (v1 !== undefined) {
            if (eb !== undefined) {
              if (eb[0] <= 0n || (eb[0] === 1n && eb[1] === 1n)) return NaN
            } else if (lmB !== undefined) {
              if (lmB.sign <= 0 || lmB.logMag === 0) return NaN
            } else if (v1 <= 0 || v1 === 1 || !Number.isFinite(v1)) {
              return NaN
            }
          }
          const getLnB = (): number => eb !== undefined ? ratLn(eb) : lmB !== undefined ? lmB.logMag : Math.log(v1!)
          if (ea !== undefined && ea[0] > 0n) {
            const lnA = ratLn(ea)
            return v1 === undefined ? lnA : lnA / getLnB()
          }
          if (v0 < minNormal || !Number.isFinite(v0)) {
            const lmA = evalLogMag(node.args[0]!)
            if (lmA !== undefined && lmA.sign > 0) {
              return v1 === undefined ? lmA.logMag : lmA.logMag / getLnB()
            }
          }
          if (v0 < 0 || Number.isNaN(v0)) return NaN
          const baseLt1 = v1 !== undefined &&
            (eb !== undefined ? eb[0] < eb[1] : lmB !== undefined ? lmB.logMag < 0 : v1 < 1)
          if (v0 === 0) return baseLt1 ? Infinity : -Infinity
          if (v0 === 1) return 0
          if (v0 === Infinity) return baseLt1 ? -Infinity : Infinity
          return v1 === undefined ? Math.log(v0) : Math.log(v0) / getLnB()
        }
        case "exp":
          return Math.exp(v0)
        case "sin":
        case "cos":
        case "tan":
          return trigDeg(node.name, node.argIsAngle === true ? v0 : (v0 * 180) / Math.PI)
        case "asin":
          return (Math.asin(v0) * 180) / Math.PI
        case "acos":
          return (Math.acos(v0) * 180) / Math.PI
        case "atan":
          return (Math.atan(v0) * 180) / Math.PI
        case "atan2": {
          if (
            Math.abs(v0) < minNormal || !Number.isFinite(v0) ||
            Math.abs(v1!) < minNormal || !Number.isFinite(v1!)
          ) {
            const lmY = evalLogMag(node.args[0]!)
            const lmX = evalLogMag(node.args[1]!)
            if (lmY !== undefined && lmX !== undefined) {
              const scale = Math.max(lmY.logMag, lmX.logMag)
              return (Math.atan2(
                lmY.sign * Math.exp(lmY.logMag - scale),
                lmX.sign * Math.exp(lmX.logMag - scale)
              ) * 180) / Math.PI
            }
            if (lmY !== undefined && v1! === 0) {
              return (Math.atan2(lmY.sign, v1!) * 180) / Math.PI
            }
            if (lmX !== undefined && v0 === 0) {
              return (Math.atan2(v0, lmX.sign) * 180) / Math.PI
            }
          }
          return (Math.atan2(v0, v1!) * 180) / Math.PI
        }
        default:
          return NaN
      }
    }
    let res = evalFloatChild(node.val)
    if (node.max !== undefined) res = Math.min(res, evalFloatChild(node.max))
    if (node.min !== undefined) res = Math.max(res, evalFloatChild(node.min))
    return res
  }
  const evalConst = (node: MathAst): Rat | undefined => {
    if (evalConstMemo.has(node)) return evalConstMemo.get(node)
    evalConstMemo.set(node, undefined)
    const res = evalConstUncached(node)
    evalConstMemo.set(node, res)
    return res
  }
  const evalConstUncached = (node: MathAst): Rat | undefined => {
    if (node._tag === "num") return node.rat
    if (node._tag === "len") return node.unit === undefined ? node.rat : [0n, 1n]
    if (node._tag === "flt") {
      if (!Number.isFinite(node.value)) return undefined
      return parseDecimalRat(node.value.toString(), false)
    }
    if (node._tag === "v4fn") {
      if (
        node.name === "abs" || node.name === "sign" || node.name === "round" || node.name === "mod" ||
        node.name === "rem"
      ) {
        const exactArgs: Array<Rat> = []
        let allExact = true
        for (const a of node.args) {
          const ea = evalConst(a)
          if (ea === undefined) {
            allExact = false
            break
          }
          exactArgs.push(ea)
        }
        if (allExact) return evalExactV4(node.name, node.strategy, exactArgs)
        return undefined
      }
      if (node.name === "hypot" || node.name === "sqrt" || node.name === "pow" || node.name === "log") {
        const exactArgs: Array<Rat> = []
        let allExact = true
        for (const a of node.args) {
          const ea = evalConst(a)
          if (ea === undefined) {
            allExact = false
            break
          }
          exactArgs.push(ea)
        }
        if (allExact) {
          const exact = evalExactV4(node.name, node.strategy, exactArgs)
          if (exact !== undefined) return exact
        }
        return undefined
      }
      if (node.name === "exp") {
        const ea = evalConst(node.args[0]!)
        if (ea !== undefined && ea[0] === 0n) return [1n, 1n]
        return undefined
      }
      const fv = evalFloat(node)
      if (!Number.isFinite(fv)) return undefined
      if (fv !== 0 && Math.abs(fv) < minNormal) return undefined
      if (fv === 0) {
        if (node.name === "hypot" && Arr.some(node.args, (a) => exactSign(a) !== 0)) return undefined
        if (node.name === "sqrt" && exactSign(node.args[0]!) !== 0) return undefined
        if (node.name === "pow" && exactSign(node.args[0]!) !== 0) return undefined
        if (node.name === "exp" && Number.isFinite(evalFloat(node.args[0]!))) return undefined
        if (node.name === "log") {
          const ea = evalConst(node.args[0]!)
          if (ea !== undefined && ea[0] > 0n && ea[0] !== ea[1]) return undefined
        }
      }
      return parseDecimalRat(fv.toString(), false)
    }
    if (node._tag === "bin") {
      const l = evalConst(node.left)
      const r = evalConst(node.right)
      if (l === undefined || r === undefined) return undefined
      if (node.op === "+") return addRat(l, r)
      if (node.op === "-") return subRat(l, r)
      if (node.op === "*") return mulRat(l, r)
      return divRat(l, r)
    }
    if (node._tag === "fn") {
      let best: Rat | undefined
      for (let i = 0; i < node.args.length; i++) {
        const arg = node.args[i]!
        const cur = evalConst(arg)
        if (cur === undefined) {
          const fv = evalFloat(arg)
          if (node.name === "min" && fv === Infinity) continue
          if (node.name === "max" && fv === -Infinity) continue
          return undefined
        }
        if (best === undefined) {
          best = cur
        } else {
          const c = cmpRat(cur, best)
          if (node.name === "min" ? c < 0 : c > 0) best = cur
        }
      }
      return best
    }
    const v = evalConst(node.val)
    let res: Rat | undefined = v
    if (res === undefined) {
      const fv = evalFloat(node.val)
      if (fv === Infinity && node.max !== undefined) {
        res = evalConst(node.max)
        if (res === undefined) return undefined
      } else if (fv === -Infinity && node.min !== undefined) {
        if (node.max !== undefined && Number.isNaN(evalFloat(node.max))) return undefined
        res = evalConst(node.min)
        if (res === undefined) return undefined
      } else {
        return undefined
      }
    } else if (node.max !== undefined) {
      const hi = evalConst(node.max)
      if (hi === undefined) {
        if (evalFloat(node.max) !== Infinity) return undefined
      } else if (cmpRat(hi, res) < 0) {
        res = hi
      }
    }
    if (node.min !== undefined) {
      const lo = evalConst(node.min)
      if (lo === undefined) {
        if (evalFloat(node.min) !== -Infinity) return undefined
      } else if (cmpRat(lo, res) > 0) {
        res = lo
      }
    }
    return res
  }
  const containsRel = (node: MathAst): boolean => {
    if (node._tag === "len") return node.unit !== undefined
    if (node._tag === "num" || node._tag === "flt") return false
    if (node._tag === "bin") return containsRel(node.left) || containsRel(node.right)
    if (node._tag === "fn" || node._tag === "v4fn") return Arr.some(node.args, containsRel)
    return containsRel(node.val) || (node.min !== undefined && containsRel(node.min)) ||
      (node.max !== undefined && containsRel(node.max))
  }
  const containsFloat = (node: MathAst): boolean => {
    if (node._tag === "flt") return true
    if (node._tag === "v4fn") {
      if (
        node.name !== "abs" && node.name !== "sign" && node.name !== "round" && node.name !== "mod" &&
        node.name !== "rem"
      ) return true
      return Arr.some(node.args, containsFloat)
    }
    if (node._tag === "num" || node._tag === "len") return false
    if (node._tag === "bin") return containsFloat(node.left) || containsFloat(node.right)
    if (node._tag === "fn") return Arr.some(node.args, containsFloat)
    return containsFloat(node.val) || (node.min !== undefined && containsFloat(node.min)) ||
      (node.max !== undefined && containsFloat(node.max))
  }
  const foldConstFloatSubtrees = (node: MathAst): MathAst | undefined => {
    if (!containsFloat(node)) return node
    if (!containsRel(node)) {
      const exact = evalConst(node)
      if (exact !== undefined) {
        return {
          _tag: "num",
          rat: exact,
          ...(exact[0] === 0n && Object.is(evalFloat(node), -0) ? { negZero: true } : {})
        }
      }
      const fv = evalFloat(node)
      if (!Number.isFinite(fv)) return undefined
      const r = parseDecimalRat(fv.toString(), false)
      return r === undefined ? undefined : { _tag: "num", rat: r, ...(Object.is(fv, -0) ? { negZero: true } : {}) }
    }
    if (node._tag === "bin") {
      const l = foldConstFloatSubtrees(node.left)
      const r = foldConstFloatSubtrees(node.right)
      if (l === undefined || r === undefined) return undefined
      return { _tag: "bin", op: node.op, left: l, right: r }
    }
    if (node._tag === "fn") {
      const nextArgs: Array<MathAst> = []
      for (const a of node.args) {
        const fa = foldConstFloatSubtrees(a)
        if (fa === undefined) return undefined
        nextArgs.push(fa)
      }
      return { _tag: "fn", name: node.name, args: nextArgs }
    }
    if (node._tag === "v4fn") {
      const nextArgs: Array<MathAst> = []
      for (const a of node.args) {
        const fa = foldConstFloatSubtrees(a)
        if (fa === undefined) return undefined
        nextArgs.push(fa)
      }
      return { ...node, args: nextArgs }
    }
    if (node._tag === "clamp") {
      const val = foldConstFloatSubtrees(node.val)
      const min = node.min !== undefined ? foldConstFloatSubtrees(node.min) : undefined
      const max = node.max !== undefined ? foldConstFloatSubtrees(node.max) : undefined
      if (
        val === undefined || (node.min !== undefined && min === undefined) ||
        (node.max !== undefined && max === undefined)
      ) {
        return undefined
      }
      return { _tag: "clamp", min, val, max }
    }
    return node
  }
  const parsed = parseMathFn(0)
  skipSep()
  if (parsed === undefined || !isLenDim(parsed.dim) || pos !== n) return undefined
  let rootAst: MathAst = parsed.ast
  if (hasFloatNode && relUnits.size > 0) {
    const folded = foldConstFloatSubtrees(rootAst)
    if (folded === undefined) return "auto"
    rootAst = folded
  }
  // Validate arithmetic and compute exact rational value at u_i = 0.
  const baseVal = evalConst(rootAst)
  if (baseVal === undefined) {
    if (relUnits.size > 0) return "auto"
    // Fall back to IEEE-754 float evaluation for expressions with ±Infinity or NaN.
    const fv = evalFloat(rootAst)
    if (!Number.isFinite(fv)) return Number.isNaN(fv) && allowNonPositive ? 0 : undefined
    if (fv <= 0) return allowNonPositive ? 0 : undefined
    return fv
  }
  if (relUnits.size === 1) {
    // Exact 1D piecewise-linear evaluation over u >= 0: zero false positives, zero false negatives.
    type PwlSeg = { readonly start: Rat; readonly slope: Rat; readonly intercept: Rat }
    type PwlRes = ReadonlyArray<PwlSeg> | "auto" | undefined
    const zeroRat: Rat = [0n, 1n]
    const pushSeg = (out: Array<PwlSeg>, start: Rat, slope: Rat, intercept: Rat): void => {
      const prev = out[out.length - 1]
      if (prev !== undefined && cmpRat(prev.slope, slope) === 0 && cmpRat(prev.intercept, intercept) === 0) return
      out.push({ start, slope, intercept })
    }
    const evalSegAt = (s: PwlSeg, x: Rat): Rat | undefined => {
      const mx = mulRat(s.slope, x)
      return mx === undefined ? undefined : addRat(mx, s.intercept)
    }
    const combinePwl = (
      a: ReadonlyArray<PwlSeg>,
      b: ReadonlyArray<PwlSeg>,
      op: "+" | "-" | "min" | "max"
    ): PwlRes => {
      const out: Array<PwlSeg> = []
      let ia = 0
      let ib = 0
      let curX: Rat = zeroRat
      while (ia < a.length && ib < b.length) {
        if (out.length > 512) return "auto"
        const sa = a[ia]!
        const sb = b[ib]!
        const nextA = ia + 1 < a.length ? a[ia + 1]!.start : undefined
        const nextB = ib + 1 < b.length ? b[ib + 1]!.start : undefined
        let nextX: Rat | undefined
        if (nextA !== undefined && nextB !== undefined) {
          nextX = cmpRat(nextA, nextB) <= 0 ? nextA : nextB
        } else {
          nextX = nextA ?? nextB
        }
        if (op === "+" || op === "-") {
          const sl = op === "+" ? addRat(sa.slope, sb.slope) : subRat(sa.slope, sb.slope)
          const ic = op === "+" ? addRat(sa.intercept, sb.intercept) : subRat(sa.intercept, sb.intercept)
          if (sl === undefined || ic === undefined) return "auto"
          pushSeg(out, curX, sl, ic)
        } else {
          const dm = subRat(sa.slope, sb.slope)
          const db = subRat(sb.intercept, sa.intercept)
          if (dm === undefined || db === undefined) return "auto"
          if (dm[0] === 0n) {
            const c = cmpRat(sa.intercept, sb.intercept)
            const win = (op === "min" ? c <= 0 : c >= 0) ? sa : sb
            pushSeg(out, curX, win.slope, win.intercept)
          } else {
            const uStar = divRat(db, dm)
            if (uStar === undefined) return "auto"
            const cmpStart = cmpRat(uStar, curX)
            const inside = cmpStart > 0 && (nextX === undefined || cmpRat(uStar, nextX) < 0)
            if (inside) {
              const va = evalSegAt(sa, curX)
              const vb = evalSegAt(sb, curX)
              if (va === undefined || vb === undefined) return "auto"
              const c = cmpRat(va, vb)
              const firstWin = (op === "min" ? c <= 0 : c >= 0) ? sa : sb
              const secondWin = firstWin === sa ? sb : sa
              pushSeg(out, curX, firstWin.slope, firstWin.intercept)
              pushSeg(out, uStar, secondWin.slope, secondWin.intercept)
            } else if (cmpStart === 0) {
              const c = cmpRat(sa.slope, sb.slope)
              const win = (op === "min" ? c <= 0 : c >= 0) ? sa : sb
              pushSeg(out, curX, win.slope, win.intercept)
            } else {
              const va = evalSegAt(sa, curX)
              const vb = evalSegAt(sb, curX)
              if (va === undefined || vb === undefined) return "auto"
              const c = cmpRat(va, vb)
              const win = (op === "min" ? c <= 0 : c >= 0) ? sa : sb
              pushSeg(out, curX, win.slope, win.intercept)
            }
          }
        }
        if (nextX === undefined) break
        curX = nextX
        if (nextA !== undefined && cmpRat(nextA, nextX) === 0) ia++
        if (nextB !== undefined && cmpRat(nextB, nextX) === 0) ib++
      }
      return out
    }
    const scalePwl = (segs: ReadonlyArray<PwlSeg>, factor: Rat): PwlRes => {
      const out: Array<PwlSeg> = []
      for (const s of segs) {
        const sl = mulRat(s.slope, factor)
        const ic = mulRat(s.intercept, factor)
        if (sl === undefined || ic === undefined) return "auto"
        pushSeg(out, s.start, sl, ic)
      }
      return out
    }
    const evalPwl = (node: MathAst): PwlRes => {
      if (node._tag === "num") return [{ start: zeroRat, slope: zeroRat, intercept: node.rat }]
      if (node._tag === "len") {
        return node.unit === undefined
          ? [{ start: zeroRat, slope: zeroRat, intercept: node.rat }]
          : [{ start: zeroRat, slope: node.rat, intercept: zeroRat }]
      }
      if (node._tag === "flt") return "auto"
      if (node._tag === "v4fn") {
        const evalArgs: Array<ReadonlyArray<PwlSeg>> = []
        for (const a of node.args) {
          const ea = evalPwl(a)
          if (ea === undefined || ea === "auto") return ea
          evalArgs.push(ea)
        }
        const constArgs: Array<Rat> = []
        let allConst = true
        for (const ea of evalArgs) {
          if (ea.length !== 1 || ea[0]!.slope[0] !== 0n) {
            allConst = false
            break
          }
          constArgs.push(ea[0]!.intercept)
        }
        if (allConst) {
          const exact = evalExactV4(node.name, node.strategy, constArgs)
          if (exact !== undefined) return [{ start: zeroRat, slope: zeroRat, intercept: exact }]
          const fv = evalFloat({
            ...node,
            args: Arr.map(constArgs, (r, idx): MathAst => ({
              _tag: "num",
              rat: r,
              ...(r[0] === 0n && Object.is(evalFloat(node.args[idx]!), -0) ? { negZero: true } : {})
            }))
          })
          if (Number.isFinite(fv)) {
            const r = parseDecimalRat(fv.toString(), false)
            if (r !== undefined) return [{ start: zeroRat, slope: zeroRat, intercept: r }]
          }
        }
        if (node.name === "abs" && evalArgs.length === 1) {
          const segs = evalArgs[0]!
          const negSegs = scalePwl(segs, [-1n, 1n])
          if (negSegs === undefined || negSegs === "auto") return negSegs
          return combinePwl(segs, negSegs, "max")
        }
        return "auto"
      }
      if (node._tag === "bin") {
        if (node.op === "+" || node.op === "-") {
          const l = evalPwl(node.left)
          if (l === undefined || l === "auto") return l
          const r = evalPwl(node.right)
          if (r === undefined || r === "auto") return r
          return combinePwl(l, r, node.op)
        }
        if (node.op === "*") {
          const l = evalPwl(node.left)
          if (l === undefined || l === "auto") return l
          const r = evalPwl(node.right)
          if (r === undefined || r === "auto") return r
          if (l.length === 1 && l[0]!.slope[0] === 0n) return scalePwl(r, l[0]!.intercept)
          if (r.length === 1 && r[0]!.slope[0] === 0n) return scalePwl(l, r[0]!.intercept)
          return "auto"
        }
        const l = evalPwl(node.left)
        if (l === undefined || l === "auto") return l
        const rPwl = evalPwl(node.right)
        if (rPwl === undefined || rPwl === "auto") return rPwl
        if (rPwl.length !== 1 || rPwl[0]!.slope[0] !== 0n) return "auto"
        const r = rPwl[0]!.intercept
        if (r[0] === 0n) return undefined
        const inv = divRat([1n, 1n], r)
        if (inv === undefined) return "auto"
        return scalePwl(l, inv)
      }
      if (node._tag === "fn") {
        let acc = evalPwl(node.args[0]!)
        if (acc === undefined || acc === "auto") return acc
        for (let i = 1; i < node.args.length; i++) {
          const cur = evalPwl(node.args[i]!)
          if (cur === undefined || cur === "auto") return cur
          acc = combinePwl(acc, cur, node.name)
          if (acc === undefined || acc === "auto") return acc
        }
        return acc
      }
      let res = evalPwl(node.val)
      if (res === undefined || res === "auto") return res
      if (node.max !== undefined) {
        const hi = evalPwl(node.max)
        if (hi === undefined || hi === "auto") return hi
        res = combinePwl(res, hi, "min")
        if (res === undefined || res === "auto") return res
      }
      if (node.min !== undefined) {
        const lo = evalPwl(node.min)
        if (lo === undefined || lo === "auto") return lo
        res = combinePwl(res, lo, "max")
        if (res === undefined || res === "auto") return res
      }
      return res
    }
    const pwl = evalPwl(rootAst)
    if (pwl === undefined) return undefined
    if (pwl === "auto") return "auto"
    if (pwl.length !== 1 || pwl[0]!.slope[0] !== 0n || cmpRat(pwl[0]!.intercept, baseVal) !== 0) return "auto"
  } else if (relUnits.size > 1) {
    // Multi-variable exact linear-form decision tree with Fourier-Motzkin feasibility pruning:
    // only accepts constant if no feasible point in R^k_{>=0} can make the expression != baseVal.
    type LinForm = { readonly c: Rat; readonly coeffs: ReadonlyMap<string, Rat> }
    type Ineq = { readonly c: Rat; readonly coeffs: ReadonlyArray<Rat>; readonly strict: boolean }
    type Branch = { readonly form: LinForm; readonly constraints: ReadonlyArray<Ineq> }
    type MultiRes = ReadonlyArray<Branch> | "auto" | undefined
    const zeroRat: Rat = [0n, 1n]
    const unitList = Array.from(relUnits).sort()
    const unitIndex = new Map<string, number>()
    for (let i = 0; i < unitList.length; i++) unitIndex.set(unitList[i]!, i)
    const formToIneq = (f: LinForm, strict: boolean): Ineq => {
      const coeffs: Array<Rat> = []
      for (let i = 0; i < unitList.length; i++) {
        coeffs.push(f.coeffs.get(unitList[i]!) ?? zeroRat)
      }
      return { c: f.c, coeffs, strict }
    }
    const negIneq = (iq: Ineq, strict: boolean): Ineq => ({
      c: [-iq.c[0], iq.c[1]],
      coeffs: Arr.map(iq.coeffs, (r) => [-r[0], r[1]] as const),
      strict
    })
    const isFeasible = (ineqs: ReadonlyArray<Ineq>): boolean => {
      // Exact rational Fourier-Motzkin elimination over u_0, ..., u_{k-1} >= 0.
      // Returns false only when provably infeasible; conservatively returns true if row cap hit.
      const k = unitList.length
      let rows: Array<Ineq> = [...ineqs]
      for (let j = 0; j < k; j++) {
        const coeffs: Array<Rat> = []
        for (let i = 0; i < k; i++) coeffs.push(i === j ? [-1n, 1n] : zeroRat)
        rows.push({ c: zeroRat, coeffs, strict: false })
      }
      for (let v = k - 1; v >= 0; v--) {
        const pos: Array<Ineq> = []
        const neg: Array<Ineq> = []
        const next: Array<Ineq> = []
        for (const r of rows) {
          const a = r.coeffs[v]!
          if (a[0] > 0n) pos.push(r)
          else if (a[0] < 0n) neg.push(r)
          else next.push(r)
        }
        for (const p of pos) {
          const ap = p.coeffs[v]!
          for (const q of neg) {
            const aq: Rat = [-q.coeffs[v]![0], q.coeffs[v]![1]]
            const c1 = divRat(p.c, ap)
            const c2 = divRat(q.c, aq)
            const nc = c1 !== undefined && c2 !== undefined ? addRat(c1, c2) : undefined
            if (nc === undefined) return true
            const nCoeffs: Array<Rat> = []
            let allZero = true
            for (let i = 0; i < v; i++) {
              const t1 = divRat(p.coeffs[i]!, ap)
              const t2 = divRat(q.coeffs[i]!, aq)
              const s = t1 !== undefined && t2 !== undefined ? addRat(t1, t2) : undefined
              if (s === undefined) return true
              if (s[0] !== 0n) allZero = false
              nCoeffs.push(s)
            }
            const strict = p.strict || q.strict
            if (allZero) {
              if (strict ? nc[0] >= 0n : nc[0] > 0n) return false
            } else {
              next.push({ c: nc, coeffs: nCoeffs, strict })
              if (next.length > 128) return true
            }
          }
        }
        rows = next
      }
      for (const r of rows) {
        if (r.strict ? r.c[0] >= 0n : r.c[0] > 0n) return false
      }
      return true
    }
    const combineLin = (a: LinForm, b: LinForm, sign: 1 | -1): LinForm | undefined => {
      const c = sign === 1 ? addRat(a.c, b.c) : subRat(a.c, b.c)
      if (c === undefined) return undefined
      const coeffs = new Map<string, Rat>()
      for (const [k, v] of a.coeffs.entries()) coeffs.set(k, v)
      for (const [k, v] of b.coeffs.entries()) {
        const prev = coeffs.get(k)
        const next = prev === undefined
          ? (sign === 1 ? v : [-v[0], v[1]] as const)
          : (sign === 1 ? addRat(prev, v) : subRat(prev, v))
        if (next === undefined) return undefined
        if (next[0] === 0n) coeffs.delete(k)
        else coeffs.set(k, next)
      }
      return { c, coeffs }
    }
    const scaleLin = (a: LinForm, f: Rat): LinForm | undefined => {
      const c = mulRat(a.c, f)
      if (c === undefined) return undefined
      const coeffs = new Map<string, Rat>()
      if (f[0] !== 0n) {
        for (const [k, v] of a.coeffs.entries()) {
          const nv = mulRat(v, f)
          if (nv === undefined) return undefined
          if (nv[0] !== 0n) coeffs.set(k, nv)
        }
      }
      return { c, coeffs }
    }
    const evalMulti = (node: MathAst, constraints: ReadonlyArray<Ineq>): MultiRes => {
      if (node._tag === "num") return [{ form: { c: node.rat, coeffs: new Map() }, constraints }]
      if (node._tag === "len") {
        if (node.unit === undefined) return [{ form: { c: node.rat, coeffs: new Map() }, constraints }]
        return [{ form: { c: zeroRat, coeffs: new Map([[node.unit, node.rat]]) }, constraints }]
      }
      if (node._tag === "flt") return "auto"
      if (node._tag === "v4fn") {
        const constArgs: Array<Rat> = []
        for (const a of node.args) {
          const ba = evalMulti(a, constraints)
          if (ba === undefined || ba === "auto") return ba
          if (ba.length !== 1 || ba[0]!.form.coeffs.size > 0) return "auto"
          constArgs.push(ba[0]!.form.c)
        }
        const exact = evalExactV4(node.name, node.strategy, constArgs)
        if (exact !== undefined) return [{ form: { c: exact, coeffs: new Map() }, constraints }]
        const fv = evalFloat({
          ...node,
          args: Arr.map(constArgs, (r, idx): MathAst => ({
            _tag: "num",
            rat: r,
            ...(r[0] === 0n && Object.is(evalFloat(node.args[idx]!), -0) ? { negZero: true } : {})
          }))
        })
        if (Number.isFinite(fv)) {
          const r = parseDecimalRat(fv.toString(), false)
          if (r !== undefined) return [{ form: { c: r, coeffs: new Map() }, constraints }]
        }
        return "auto"
      }
      if (node._tag === "bin") {
        if (node.op === "+" || node.op === "-") {
          const leftB = evalMulti(node.left, constraints)
          if (leftB === undefined || leftB === "auto") return leftB
          const out: Array<Branch> = []
          const sign: 1 | -1 = node.op === "+" ? 1 : -1
          for (const lb of leftB) {
            const rightB = evalMulti(node.right, lb.constraints)
            if (rightB === undefined || rightB === "auto") return rightB
            for (const rb of rightB) {
              const f = combineLin(lb.form, rb.form, sign)
              if (f === undefined) return "auto"
              out.push({ form: f, constraints: rb.constraints })
              if (out.length > 64) return "auto"
            }
          }
          return out
        }
        if (node.op === "*") {
          const leftB = evalMulti(node.left, constraints)
          if (leftB === undefined || leftB === "auto") return leftB
          const out: Array<Branch> = []
          for (const lb of leftB) {
            const rightB = evalMulti(node.right, lb.constraints)
            if (rightB === undefined || rightB === "auto") return rightB
            for (const rb of rightB) {
              const f = lb.form.coeffs.size === 0
                ? scaleLin(rb.form, lb.form.c)
                : rb.form.coeffs.size === 0
                ? scaleLin(lb.form, rb.form.c)
                : undefined
              if (f === undefined) return "auto"
              out.push({ form: f, constraints: rb.constraints })
              if (out.length > 64) return "auto"
            }
          }
          return out
        }
        const rightB = evalMulti(node.right, constraints)
        if (rightB === undefined || rightB === "auto") return rightB
        if (rightB.length !== 1 || rightB[0]!.form.coeffs.size > 0) return "auto"
        const r = rightB[0]!.form.c
        if (r[0] === 0n) return undefined
        const inv = divRat([1n, 1n], r)
        if (inv === undefined) return "auto"
        const leftB = evalMulti(node.left, constraints)
        if (leftB === undefined || leftB === "auto") return leftB
        const out: Array<Branch> = []
        for (const lb of leftB) {
          const f = scaleLin(lb.form, inv)
          if (f === undefined) return "auto"
          out.push({ form: f, constraints: lb.constraints })
        }
        return out
      }
      const combineMinMax = (
        leftB: ReadonlyArray<Branch>,
        rightNode: MathAst,
        op: "min" | "max"
      ): MultiRes => {
        const out: Array<Branch> = []
        for (const lb of leftB) {
          const rightB = evalMulti(rightNode, lb.constraints)
          if (rightB === undefined || rightB === "auto") return rightB
          for (const rb of rightB) {
            const diff = combineLin(lb.form, rb.form, -1)
            if (diff === undefined) return "auto"
            if (diff.coeffs.size === 0) {
              const win = (op === "min" ? diff.c[0] <= 0n : diff.c[0] >= 0n) ? lb.form : rb.form
              out.push({ form: win, constraints: rb.constraints })
            } else {
              let allNonPos = diff.c[0] <= 0n
              let allNonNeg = diff.c[0] >= 0n
              for (const v of diff.coeffs.values()) {
                if (v[0] > 0n) allNonPos = false
                if (v[0] < 0n) allNonNeg = false
              }
              if (allNonPos) {
                out.push({ form: op === "min" ? lb.form : rb.form, constraints: rb.constraints })
              } else if (allNonNeg) {
                out.push({ form: op === "min" ? rb.form : lb.form, constraints: rb.constraints })
              } else {
                const leIneq = formToIneq(diff, false)
                const geIneq = negIneq(leIneq, false)
                const leStrictOk = isFeasible([...rb.constraints, formToIneq(diff, true)])
                const geStrictOk = isFeasible([...rb.constraints, negIneq(leIneq, true)])
                if (!geStrictOk) {
                  // diff <= 0 holds everywhere on rb.constraints (no split needed)
                  out.push({ form: op === "min" ? lb.form : rb.form, constraints: rb.constraints })
                } else if (!leStrictOk) {
                  // diff >= 0 holds everywhere on rb.constraints (no split needed)
                  out.push({ form: op === "min" ? rb.form : lb.form, constraints: rb.constraints })
                } else {
                  out.push({ form: op === "min" ? lb.form : rb.form, constraints: [...rb.constraints, leIneq] })
                  out.push({ form: op === "min" ? rb.form : lb.form, constraints: [...rb.constraints, geIneq] })
                }
              }
            }
            if (out.length > 64) return "auto"
          }
        }
        return out
      }
      if (node._tag === "fn") {
        let acc = evalMulti(node.args[0]!, constraints)
        if (acc === undefined || acc === "auto") return acc
        for (let i = 1; i < node.args.length; i++) {
          acc = combineMinMax(acc, node.args[i]!, node.name)
          if (acc === undefined || acc === "auto") return acc
        }
        return acc
      }
      let res = evalMulti(node.val, constraints)
      if (res === undefined || res === "auto") return res
      if (node.max !== undefined) {
        res = combineMinMax(res, node.max, "min")
        if (res === undefined || res === "auto") return res
      }
      if (node.min !== undefined) {
        res = combineMinMax(res, node.min, "max")
        if (res === undefined || res === "auto") return res
      }
      return res
    }
    const branches = evalMulti(rootAst, [])
    if (branches === undefined) return undefined
    if (branches === "auto") return "auto"
    for (const b of branches) {
      if (b.form.coeffs.size === 0 && cmpRat(b.form.c, baseVal) === 0) continue
      const deltaC = subRat(b.form.c, baseVal)
      if (deltaC === undefined) return "auto"
      const deltaForm: LinForm = { c: deltaC, coeffs: b.form.coeffs }
      const ltIneq = formToIneq(deltaForm, true)
      const gtIneq = negIneq(ltIneq, true)
      if (isFeasible([...b.constraints, ltIneq]) || isFeasible([...b.constraints, gtIneq])) return "auto"
    }
  }
  if (baseVal[0] <= 0n) {
    if (allowNonPositive && outRat !== undefined) outRat.value = [0n, 1n]
    return allowNonPositive ? 0 : undefined
  }
  const finalPt = ratToNumber(baseVal[0], baseVal[1])
  if (!Number.isFinite(finalPt) || finalPt <= 0) {
    if (allowNonPositive && finalPt === 0 && outRat !== undefined) outRat.value = [0n, 1n]
    return allowNonPositive && finalPt === 0 ? 0 : undefined
  }
  if (outRat !== undefined) outRat.value = baseVal
  return finalPt
}

const svgLengthRat = (raw: string | undefined): readonly [bigint, bigint] | undefined => {
  if (raw === undefined) return undefined
  const trimmed = trimCssSep(raw)
  const numMatch = /^\+?((?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?)/i.exec(trimmed)
  if (numMatch === null) return undefined
  const rat = parseDecimalRat(numMatch[1]!, true)
  if (rat === undefined || rat[0] <= 0n) return undefined
  const rest = Str.slice(numMatch[0].length)(trimmed)
  let uRat: readonly [bigint, bigint] | undefined
  if (rest === "") {
    uRat = [3n, 4n]
  } else {
    const unitId = readCssIdent(rest, 0)
    if (unitId === undefined || unitId.end !== rest.length) return undefined
    uRat = cssUnitToPtRat(Str.toLowerCase(unitId.ident))
  }
  if (uRat === undefined) return undefined
  const res = ratToNumber(rat[0] * uRat[0], rat[1] * uRat[1])
  return Number.isFinite(res) && res > 0 ? [rat[0] * uRat[0], rat[1] * uRat[1]] : undefined
}

const svgLengthPx = (raw: string | undefined): number | undefined => {
  const rat = svgLengthRat(raw)
  if (rat === undefined) return undefined
  const res = ratToNumber(rat[0], rat[1])
  return Number.isFinite(res) && res > 0 ? res : undefined
}

const decodeXmlChars = (s: string | undefined, isTextContent = false): string | undefined => {
  if (s === undefined) return undefined
  // XML 1.0 §3.3.3 Attribute-Value Normalization vs §2.11 End-of-Line Handling for element text
  const norm = isTextContent ? Str.replace(/\r\n|\r/g, "\n")(s) : Str.replace(/\r\n|[\r\n\t]/g, " ")(s)
  if (!Str.includes("&")(norm)) return norm
  const re = /&(?:#(?:x([0-9a-f]+)|(\d+))|(quot|apos|amp|lt|gt));/gi
  const out: Array<string> = []
  let last = 0
  let m: RegExpExecArray | null
  while ((m = re.exec(norm)) !== null) {
    out.push(Str.slice(last, m.index)(norm))
    if (m[3] !== undefined) {
      const named = Str.toLowerCase(m[3])
      out.push(
        named === "quot" ? "\"" : named === "apos" ? "'" : named === "amp" ? "&" : named === "lt" ? "<" : ">"
      )
    } else {
      const cp = m[1] !== undefined ? Number.parseInt(m[1], 16) : Number.parseInt(m[2]!, 10)
      if (Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff) out.push(String.fromCodePoint(cp))
    }
    last = m.index + m[0].length
  }
  out.push(Str.slice(last)(norm))
  return Arr.join(out, "")
}

const findAfter = (src: string, needle: string, from: number): number => {
  const found = Str.indexOf(needle)(Str.slice(from)(src))
  return Option.isSome(found) ? from + found.value : -1
}

const findSvgOpenTag = (src: string): string | undefined => {
  let i = src[0] === "\ufeff" ? 1 : 0
  const n = src.length
  while (i < n) {
    while (i < n && (src[i] === " " || src[i] === "\t" || src[i] === "\r" || src[i] === "\n")) i++
    if (i >= n || src[i] !== "<") return undefined
    if (Str.startsWith("<!--", i)(src)) {
      const end = findAfter(src, "-->", i + 4)
      if (end < 0) return undefined
      i = end + 3
    } else if (Str.startsWith("<?", i)(src)) {
      const end = findAfter(src, "?>", i + 2)
      if (end < 0) return undefined
      i = end + 2
    } else if (/^<!doctype\b/i.test(Str.slice(i, i + 12)(src))) {
      i += 9
      let inBracket = false
      let quote: string | undefined
      while (i < n) {
        const ch = src[i]!
        if (quote !== undefined) {
          if (ch === quote) quote = undefined
          i++
        } else if (ch === "\"" || ch === "'") {
          quote = ch
          i++
        } else if (inBracket && Str.startsWith("<!--", i)(src)) {
          const end = findAfter(src, "-->", i + 4)
          if (end < 0) return undefined
          i = end + 3
        } else if (inBracket && Str.startsWith("<?", i)(src)) {
          const end = findAfter(src, "?>", i + 2)
          if (end < 0) return undefined
          i = end + 2
        } else if (ch === "[") {
          inBracket = true
          i++
        } else if (ch === "]") {
          inBracket = false
          i++
        } else if (ch === ">" && !inBracket) {
          i++
          break
        } else {
          i++
        }
      }
    } else {
      const m = /^<(?:[^ \t\r\n/>"'<:]+:)?svg(?=[ \t\r\n/>])((?:"[^"]*"|'[^']*'|[^>"'])*)>/i.exec(Str.slice(i)(src))
      return m?.[1]
    }
  }
  return undefined
}

const splitCssDeclarations = (style: string): ReadonlyArray<string> => {
  const decls: Array<string> = []
  let buf: Array<string> = []
  let quote: string | undefined
  const blocks: Array<string> = []
  let i = 0
  const n = style.length
  while (i < n) {
    const ch = style[i]!
    if (quote !== undefined) {
      if (ch === "\n" || ch === "\r" || ch === "\f") {
        quote = undefined
        buf.push(ch)
        i++
        continue
      }
      buf.push(ch)
      if (ch === "\\" && i + 1 < n) {
        const hexMatch = /^[0-9a-fA-F]{1,6}/.exec(Str.slice(i + 1, i + 7)(style))
        if (hexMatch !== null) {
          buf.push(hexMatch[0])
          i += 1 + hexMatch[0].length
          if (i < n && style[i] === "\r" && i + 1 < n && style[i + 1] === "\n") {
            buf.push("\r", "\n")
            i += 2
          } else if (i < n && isCssWs(style[i]!)) {
            buf.push(style[i]!)
            i++
          }
        } else if (style[i + 1] === "\r" && i + 2 < n && style[i + 2] === "\n") {
          buf.push(style[i + 1]!, style[i + 2]!)
          i += 3
        } else {
          buf.push(style[i + 1]!)
          i += 2
        }
        continue
      }
      if (ch === quote) quote = undefined
      i++
    } else if (
      (ch === "u" || ch === "U" || ch === "\\") &&
      (i === 0 || !/[a-zA-Z0-9_-]/.test(style[i - 1]!)) &&
      (() => {
        const id = readCssIdent(style, i)
        return id !== undefined && id.end < n && style[id.end] === "(" && Str.toLowerCase(id.ident) === "url"
      })()
    ) {
      const id = readCssIdent(style, i)!
      buf.push(Str.slice(i, id.end + 1)(style))
      i = id.end + 1
      while (i < n && isCssWs(style[i]!)) {
        buf.push(style[i]!)
        i++
      }
      if (i < n && style[i] !== "\"" && style[i] !== "'") {
        while (i < n) {
          const uc = style[i]!
          buf.push(uc)
          if (uc === "\\" && i + 1 < n) {
            buf.push(style[i + 1]!)
            i += 2
            continue
          }
          i++
          if (uc === ")") break
        }
      } else {
        blocks.push(")")
      }
    } else if (ch === "\\" && i + 1 < n) {
      buf.push(ch, style[i + 1]!)
      i += 2
    } else if (ch === "\"" || ch === "'") {
      quote = ch
      buf.push(ch)
      i++
    } else if (ch === "/" && i + 1 < n && style[i + 1] === "*") {
      const end = findAfter(style, "*/", i + 2)
      buf.push("\u0000")
      if (end < 0) break
      i = end + 2
    } else if (ch === "(" || ch === "[" || ch === "{") {
      blocks.push(ch === "(" ? ")" : ch === "[" ? "]" : "}")
      buf.push(ch)
      i++
    } else if (ch === ")" || ch === "]" || ch === "}") {
      if (blocks.length > 0 && blocks[blocks.length - 1] === ch) blocks.pop()
      buf.push(ch)
      i++
    } else if (ch === ";" && blocks.length === 0) {
      decls.push(Arr.join(buf, ""))
      buf = []
      i++
    } else {
      buf.push(ch === "\u0000" ? "\ufffd" : ch)
      i++
    }
  }
  if (buf.length > 0) decls.push(Arr.join(buf, ""))
  return decls
}

const inspectSvgSize = (bytes: Uint8Array): readonly [number, number] => {
  const encoding = bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe
    ? "utf-16le"
    : bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff
    ? "utf-16be"
    : bytes.length >= 4 && bytes[0] !== 0 && bytes[1] === 0 && bytes[2] !== 0 && bytes[3] === 0
    ? "utf-16le"
    : bytes.length >= 4 && bytes[0] === 0 && bytes[1] !== 0 && bytes[2] === 0 && bytes[3] !== 0
    ? "utf-16be"
    : "utf-8"
  const head = new TextDecoder(encoding, { fatal: false }).decode(bytes.subarray(0, 262144))
  const tag = findSvgOpenTag(head)
  if (tag === undefined) return [72, 72]
  let wAttr: string | undefined
  let hAttr: string | undefined
  let vb: string | undefined
  let styleAttr: string | undefined
  let idAttr: string | undefined
  let classAttr: string | undefined
  let fontSizeAttr: string | undefined
  const svgAttrs = new Map<string, string>()
  const attrRe = /(?:^|[ \t\r\n])([^ \t\r\n=/>"'<]+)[ \t\r\n]*=[ \t\r\n]*(?:"([^"]*)"|'([^']*)')/g
  let m: RegExpExecArray | null
  while ((m = attrRe.exec(tag)) !== null) {
    const name = m[1]!
    const val = m[2] ?? m[3]
    if (val !== undefined && !svgAttrs.has(name)) svgAttrs.set(name, decodeXmlChars(val) ?? "")
    if (name === "width") wAttr = val
    else if (name === "height") hAttr = val
    else if (name === "viewBox") vb = val
    else if (name === "style") styleAttr = val
    else if (name === "id") idAttr = val
    else if (name === "class") classAttr = val
    else if (name === "font-size") fontSizeAttr = val
  }
  const svgId = decodeXmlChars(idAttr)
  const svgClasses = new Set<string>()
  const classDecoded = decodeXmlChars(classAttr)
  if (classDecoded !== undefined) {
    for (const part of Str.split(/[ \t\r\n\f]+/)(classDecoded)) {
      if (part !== "") svgClasses.add(part)
    }
  }
  type CssPrio = readonly [
    imp: number,
    inline: number,
    ids: number,
    cls: number,
    types: number,
    order: number
  ]
  const prioGe = (a: CssPrio, b: CssPrio | undefined): boolean => {
    if (b === undefined) return true
    for (let i = 0; i < 6; i++) {
      if (a[i]! !== b[i]!) return a[i]! > b[i]!
    }
    return true
  }
  let styleW: number | "auto" | undefined
  let styleH: number | "auto" | undefined
  let styleWRaw: string | undefined
  let styleHRaw: string | undefined
  type FontSizeVal = { readonly pt: number; readonly rat: readonly [bigint, bigint] }
  let styleFontSize: FontSizeVal | "unknown" | undefined
  let styleWPrio: CssPrio | undefined
  let styleHPrio: CssPrio | undefined
  let styleFontSizePrio: CssPrio | undefined
  let declOrder = 0
  const fontStretchKeywords: ReadonlySet<string> = new Set([
    "ultra-condensed",
    "extra-condensed",
    "condensed",
    "semi-condensed",
    "semi-expanded",
    "expanded",
    "extra-expanded",
    "ultra-expanded"
  ])
  const cssWideKeywords: ReadonlySet<string> = new Set([
    "initial",
    "unset",
    "inherit",
    "revert",
    "revert-layer"
  ])
  const fontSizeRelKeywords: ReadonlySet<string> = new Set([
    "smaller",
    "larger",
    "xx-small",
    "x-small",
    "small",
    "medium",
    "large",
    "x-large",
    "xx-large",
    "xxx-large"
  ])
  const zeroFontSize: FontSizeVal = { pt: 0, rat: [0n, 1n] }
  const parseFontSizeVal = (
    valStr: string,
    inShorthand = false,
    allowUnitless = false
  ): FontSizeVal | "unknown" | undefined => {
    const kwId = readCssIdent(valStr, 0)
    if (kwId !== undefined && kwId.end === valStr.length) {
      const kw = Str.toLowerCase(kwId.ident)
      if (!inShorthand && cssWideKeywords.has(kw)) return "unknown"
      if (fontSizeRelKeywords.has(kw)) return "unknown"
      return undefined
    }
    const relNum = /^([+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?)/i.exec(valStr)
    if (relNum !== null) {
      const numVal = Number(relNum[1]!)
      if (!Number.isFinite(numVal) || numVal < 0) return undefined
      const unitRest = Str.slice(relNum[0].length)(valStr)
      if (unitRest === "") {
        if (numVal === 0) return zeroFontSize
        if (!allowUnitless) return undefined
        const rat = svgLengthRat(valStr)
        return rat !== undefined ? { pt: ratToNumber(rat[0], rat[1]), rat } : undefined
      }
      if (unitRest === "%") return numVal === 0 ? zeroFontSize : "unknown"
      const uId = readCssIdent(unitRest, 0)
      if (uId === undefined || uId.end !== unitRest.length) return undefined
      const uLow = Str.toLowerCase(uId.ident)
      if (cssRelativeLengthUnits.has(uLow)) return numVal === 0 ? zeroFontSize : "unknown"
      if (cssUnitToPtRat(uLow) !== undefined) {
        if (numVal === 0) return zeroFontSize
        const rat = svgLengthRat(valStr)
        return rat !== undefined ? { pt: ratToNumber(rat[0], rat[1]), rat } : undefined
      }
      return undefined
    }
    const outRat: { value?: readonly [bigint, bigint] } = {}
    const math = evalCssMathPx(valStr, true, undefined, outRat)
    if (typeof math === "number") {
      const rat = outRat.value ?? parseDecimalRat(math.toString(), false)
      return rat !== undefined ? { pt: math, rat } : undefined
    }
    return math === "auto" ? "unknown" : undefined
  }
  const genericFontFamilies: ReadonlySet<string> = new Set([
    "serif",
    "sans-serif",
    "cursive",
    "fantasy",
    "monospace",
    "system-ui",
    "math"
  ])
  const classifyCssMathType = (raw: string): "num" | "angle" | "length" | undefined => {
    const expr = trimCssSep(raw)
    const n = expr.length
    let pos = 0
    const skipSep = (): boolean => {
      let hadWs = false
      while (pos < n) {
        if (isCssWs(expr[pos]!)) {
          hadWs = true
          pos++
        } else if (expr[pos] === "\u0000") {
          pos++
        } else if (expr[pos] === "/" && pos + 1 < n && expr[pos + 1] === "*") {
          const end = findAfter(expr, "*/", pos + 2)
          pos = end < 0 ? n : end + 2
        } else {
          break
        }
      }
      return hadWs
    }
    type Dim = {
      readonly len: number
      readonly ang: number
      readonly time: number
      readonly freq: number
      readonly res: number
    }
    const dimNum: Dim = { len: 0, ang: 0, time: 0, freq: 0, res: 0 }
    const dimLen: Dim = { len: 1, ang: 0, time: 0, freq: 0, res: 0 }
    const dimAng: Dim = { len: 0, ang: 1, time: 0, freq: 0, res: 0 }
    const dimTime: Dim = { len: 0, ang: 0, time: 1, freq: 0, res: 0 }
    const dimFreq: Dim = { len: 0, ang: 0, time: 0, freq: 1, res: 0 }
    const dimRes: Dim = { len: 0, ang: 0, time: 0, freq: 0, res: 1 }
    const sameDim = (a: Dim, b: Dim): boolean =>
      a.len === b.len && a.ang === b.ang && a.time === b.time && a.freq === b.freq && a.res === b.res
    const isNumDim = (d: Dim): boolean => d.len === 0 && d.ang === 0 && d.time === 0 && d.freq === 0 && d.res === 0
    const isAngDim = (d: Dim): boolean => d.len === 0 && d.ang === 1 && d.time === 0 && d.freq === 0 && d.res === 0
    const parseSum = (depth: number): Dim | undefined => {
      if (depth > 32) return undefined
      const left = parseProduct(depth)
      if (left === undefined) return undefined
      while (true) {
        const saved = pos
        const hadWsBefore = skipSep()
        if (pos >= n) {
          pos = saved
          break
        }
        const op = expr[pos]!
        if ((op === "+" || op === "-") && hadWsBefore) {
          pos++
          const hadWsAfter = skipSep()
          if (!hadWsAfter) return undefined
          const right = parseProduct(depth)
          if (right === undefined || !sameDim(right, left)) return undefined
        } else {
          pos = saved
          break
        }
      }
      return left
    }
    const parseProduct = (depth: number): Dim | undefined => {
      let left = parseVal(depth)
      if (left === undefined) return undefined
      while (true) {
        const saved = pos
        skipSep()
        if (pos >= n) {
          pos = saved
          break
        }
        const op = expr[pos]!
        if (op === "*" || op === "/") {
          pos++
          skipSep()
          const right = parseVal(depth)
          if (right === undefined) return undefined
          left = op === "*"
            ? {
              len: left.len + right.len,
              ang: left.ang + right.ang,
              time: left.time + right.time,
              freq: left.freq + right.freq,
              res: left.res + right.res
            }
            : {
              len: left.len - right.len,
              ang: left.ang - right.ang,
              time: left.time - right.time,
              freq: left.freq - right.freq,
              res: left.res - right.res
            }
        } else {
          pos = saved
          break
        }
      }
      return left
    }
    const parseArgs = (depth: number, allowNoneAt02: boolean): ReadonlyArray<Dim | "none"> | undefined => {
      const args: Array<Dim | "none"> = []
      while (true) {
        skipSep()
        let cur: Dim | "none" | undefined
        if (allowNoneAt02 && (args.length === 0 || args.length === 2)) {
          const noneId = readCssIdent(expr, pos)
          if (noneId !== undefined && Str.toLowerCase(noneId.ident) === "none") {
            pos = noneId.end
            cur = "none"
          }
        }
        if (cur === undefined) cur = parseSum(depth + 1)
        if (cur === undefined) return undefined
        args.push(cur)
        skipSep()
        if (pos >= n) return undefined
        if (expr[pos] === ")") {
          pos++
          return args
        }
        if (expr[pos] === ",") {
          pos++
          continue
        }
        return undefined
      }
    }
    const parseVal = (depth: number): Dim | undefined => {
      skipSep()
      if (pos >= n) return undefined
      if (expr[pos] === "(") {
        pos++
        const inner = parseSum(depth + 1)
        skipSep()
        if (inner === undefined || pos >= n || expr[pos] !== ")") return undefined
        pos++
        return inner
      }
      const ch = expr[pos]!
      if (
        (ch >= "0" && ch <= "9") ||
        ((ch === "." || ch === "+" || ch === "-") && pos + 1 < n &&
          ((expr[pos + 1]! >= "0" && expr[pos + 1]! <= "9") ||
            (expr[pos + 1] === "." && pos + 2 < n && expr[pos + 2]! >= "0" && expr[pos + 2]! <= "9")))
      ) {
        const nm = /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?/i.exec(Str.slice(pos)(expr))
        if (nm === null) return undefined
        pos += nm[0].length
        if (pos < n && expr[pos] === "%") {
          pos++
          return dimLen
        }
        const uId = pos < n ? readCssIdent(expr, pos) : undefined
        if (uId !== undefined) {
          pos = uId.end
          const u = Str.toLowerCase(uId.ident)
          if (u === "deg" || u === "rad" || u === "grad" || u === "turn") return dimAng
          if (u === "s" || u === "ms") return dimTime
          if (u === "hz" || u === "khz") return dimFreq
          if (u === "dpi" || u === "dpcm" || u === "dppx" || u === "x") return dimRes
          if (cssRelativeLengthUnits.has(u) || cssUnitToPtRat(u) !== undefined) return dimLen
          return undefined
        }
        return dimNum
      }
      const id = readCssIdent(expr, pos)
      if (id === undefined) return undefined
      const low = Str.toLowerCase(id.ident)
      if (id.end < n && expr[id.end] === "(") {
        pos = id.end + 1
        if (low === "calc") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 1 || args[0] === "none") return undefined
          return args[0]
        }
        if (low === "min" || low === "max" || low === "hypot") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length < 1 || args[0] === "none") return undefined
          const first = args[0]!
          for (let ai = 1; ai < args.length; ai++) {
            const a = args[ai]!
            if (a === "none" || !sameDim(a, first)) return undefined
          }
          return first
        }
        if (low === "clamp") {
          const args = parseArgs(depth, true)
          if (args === undefined || args.length !== 3 || args[1] === "none") return undefined
          const mid = args[1]!
          if (args[0] !== "none" && !sameDim(args[0]!, mid)) return undefined
          if (args[2] !== "none" && !sameDim(args[2]!, mid)) return undefined
          return mid
        }
        if (low === "round") {
          skipSep()
          const stratId = readCssIdent(expr, pos)
          if (stratId !== undefined) {
            const sk = Str.toLowerCase(stratId.ident)
            if (sk === "nearest" || sk === "up" || sk === "down" || sk === "to-zero") {
              pos = stratId.end
              skipSep()
              if (pos >= n || expr[pos] !== ",") return undefined
              pos++
            }
          }
          const args = parseArgs(depth, false)
          if (args === undefined || (args.length !== 1 && args.length !== 2)) return undefined
          const a0 = args[0]!
          if (a0 === "none") return undefined
          if (args.length === 1) return isNumDim(a0) ? dimNum : undefined
          const a1 = args[1]!
          if (a1 === "none" || !sameDim(a0, a1)) return undefined
          return a0
        }
        if (low === "mod" || low === "rem") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 2 || args[0] === "none" || args[1] === "none") return undefined
          return sameDim(args[0]!, args[1]!) ? args[0]! : undefined
        }
        if (low === "abs") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 1 || args[0] === "none") return undefined
          return args[0]!
        }
        if (low === "sign") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 1 || args[0] === "none") return undefined
          return dimNum
        }
        if (low === "sqrt" || low === "exp") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 1 || args[0] === "none") return undefined
          return isNumDim(args[0]!) ? dimNum : undefined
        }
        if (low === "pow") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 2 || args[0] === "none" || args[1] === "none") return undefined
          return isNumDim(args[0]!) && isNumDim(args[1]!) ? dimNum : undefined
        }
        if (low === "log") {
          const args = parseArgs(depth, false)
          if (args === undefined || (args.length !== 1 && args.length !== 2)) return undefined
          if (args[0] === "none" || !isNumDim(args[0]!)) return undefined
          if (args.length === 2 && (args[1] === "none" || !isNumDim(args[1]!))) return undefined
          return dimNum
        }
        if (low === "sin" || low === "cos" || low === "tan") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 1 || args[0] === "none") return undefined
          return isNumDim(args[0]!) || isAngDim(args[0]!) ? dimNum : undefined
        }
        if (low === "asin" || low === "acos" || low === "atan") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 1 || args[0] === "none") return undefined
          return isNumDim(args[0]!) ? dimAng : undefined
        }
        if (low === "atan2") {
          const args = parseArgs(depth, false)
          if (args === undefined || args.length !== 2 || args[0] === "none" || args[1] === "none") return undefined
          return sameDim(args[0]!, args[1]!) ? dimAng : undefined
        }
        return undefined
      }
      if (low === "pi" || low === "e" || low === "infinity" || low === "-infinity" || low === "nan") {
        pos = id.end
        return dimNum
      }
      return undefined
    }
    const id = readCssIdent(expr, 0)
    if (id === undefined || id.end >= n || expr[id.end] !== "(") return undefined
    const res = parseVal(0)
    skipSep()
    if (pos !== n || res === undefined) return undefined
    if (res.time !== 0 || res.freq !== 0 || res.res !== 0) return undefined
    if (res.len === 0 && res.ang === 0) return "num"
    if (res.len === 1 && res.ang === 0) return "length"
    if (res.len === 0 && res.ang === 1) return "angle"
    return undefined
  }
  const parseFontShorthandSize = (valStr: string): FontSizeVal | "unknown" | undefined => {
    type FontTok =
      | { readonly kind: "string"; readonly raw: string }
      | { readonly kind: "slash" }
      | { readonly kind: "comma" }
      | { readonly kind: "fn"; readonly raw: string }
      | { readonly kind: "ident"; readonly raw: string; readonly ident: string }
      | { readonly kind: "num"; readonly raw: string; readonly value: number }
      | { readonly kind: "other"; readonly raw: string }
    const tokens: Array<FontTok> = []
    let i = 0
    const n = valStr.length
    while (i < n) {
      if (isCssSep(valStr[i]!)) {
        i++
        continue
      }
      if (valStr[i] === "/" && i + 1 < n && valStr[i + 1] === "*") {
        const end = findAfter(valStr, "*/", i + 2)
        i = end < 0 ? n : end + 2
        continue
      }
      const ch = valStr[i]!
      if (ch === "\"" || ch === "'") {
        const q = readCssQuotedString(valStr, i)
        if (q === undefined) return undefined
        tokens.push({ kind: "string", raw: Str.slice(i, q.end)(valStr) })
        i = q.end
        continue
      }
      if (ch === "/") {
        tokens.push({ kind: "slash" })
        i++
        continue
      }
      if (ch === ",") {
        tokens.push({ kind: "comma" })
        i++
        continue
      }
      if (
        (ch >= "0" && ch <= "9") ||
        ((ch === "." || ch === "+" || ch === "-") && i + 1 < n &&
          ((valStr[i + 1]! >= "0" && valStr[i + 1]! <= "9") ||
            (valStr[i + 1] === "." && i + 2 < n && valStr[i + 2]! >= "0" && valStr[i + 2]! <= "9")))
      ) {
        const nm = /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?/i.exec(Str.slice(i)(valStr))
        if (nm === null) return undefined
        const uStart = i + nm[0].length
        if (uStart < n && valStr[uStart] === "%") {
          tokens.push({ kind: "other", raw: Str.slice(i, uStart + 1)(valStr) })
          i = uStart + 1
          continue
        }
        const uId = uStart < n ? readCssIdent(valStr, uStart) : undefined
        if (uId !== undefined) {
          tokens.push({ kind: "other", raw: Str.slice(i, uId.end)(valStr) })
          i = uId.end
          continue
        }
        tokens.push({ kind: "num", raw: nm[0], value: Number(nm[0]) })
        i = uStart
        continue
      }
      const id = readCssIdent(valStr, i)
      if (id !== undefined) {
        if (id.end < n && valStr[id.end] === "(") {
          let j = id.end + 1
          let depth = 1
          while (j < n && depth > 0) {
            const fc = valStr[j]!
            if (fc === "/" && j + 1 < n && valStr[j + 1] === "*") {
              const end = findAfter(valStr, "*/", j + 2)
              j = end < 0 ? n : end + 2
            } else if (fc === "\"" || fc === "'") {
              const q = readCssQuotedString(valStr, j)
              if (q === undefined) return undefined
              j = q.end
            } else if (fc === "\\" && j + 1 < n) {
              j += 2
            } else if (fc === "(") {
              depth++
              j++
            } else if (fc === ")") {
              depth--
              j++
            } else {
              j++
            }
          }
          if (depth !== 0) return undefined
          tokens.push({ kind: "fn", raw: Str.slice(i, j)(valStr) })
          i = j
          continue
        }
        tokens.push({ kind: "ident", raw: Str.slice(i, id.end)(valStr), ident: id.ident })
        i = id.end
        continue
      }
      return undefined
    }
    if (tokens.length === 0) return undefined
    if (tokens.length === 1 && tokens[0]!.kind === "ident") {
      const kw = Str.toLowerCase(tokens[0]!.ident)
      if (
        cssWideKeywords.has(kw) ||
        kw === "caption" || kw === "icon" || kw === "menu" || kw === "message-box" || kw === "small-caption" ||
        kw === "status-bar"
      ) {
        return "unknown"
      }
      return undefined
    }
    let idx = 0
    let hasStyle = false
    let hasVariant = false
    let hasWeight = false
    let hasStretch = false
    let normalCount = 0
    while (idx < tokens.length) {
      const tok = tokens[idx]!
      if (tok.kind === "ident") {
        const low = Str.toLowerCase(tok.ident)
        if (low === "normal") {
          normalCount++
          idx++
          continue
        }
        if (low === "italic" || low === "oblique") {
          if (hasStyle) return undefined
          hasStyle = true
          idx++
          if (low === "oblique" && idx < tokens.length) {
            const angTok = tokens[idx]!
            if (angTok.kind === "fn") {
              if (classifyCssMathType(angTok.raw) === "angle") idx++
            } else if (angTok.kind === "other") {
              const angRaw = angTok.raw
              const angNum = /^([+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?)/i.exec(angRaw)
              if (angNum !== null) {
                const angUnitId = readCssIdent(angRaw, angNum[0].length)
                if (angUnitId !== undefined && angUnitId.end === angRaw.length) {
                  const au = Str.toLowerCase(angUnitId.ident)
                  const av = Number(angNum[1]!)
                  const deg = au === "deg"
                    ? av
                    : au === "rad"
                    ? (av * 180) / Math.PI
                    : au === "grad"
                    ? av * 0.9
                    : au === "turn"
                    ? av * 360
                    : undefined
                  if (deg !== undefined) {
                    if (!Number.isFinite(deg) || !Num.between({ minimum: -90, maximum: 90 })(deg)) return undefined
                    idx++
                  }
                }
              }
            }
          }
          continue
        }
        if (low === "small-caps") {
          if (hasVariant) return undefined
          hasVariant = true
          idx++
          continue
        }
        if (low === "bold" || low === "bolder" || low === "lighter") {
          if (hasWeight) return undefined
          hasWeight = true
          idx++
          continue
        }
        if (fontStretchKeywords.has(low)) {
          if (hasStretch) return undefined
          hasStretch = true
          idx++
          continue
        }
        break
      }
      if (tok.kind === "num") {
        if (Num.between({ minimum: 1, maximum: 1000 })(tok.value) && idx + 1 < tokens.length) {
          if (hasWeight) return undefined
          hasWeight = true
          idx++
          continue
        }
        break
      }
      if (tok.kind === "fn" && idx + 1 < tokens.length && classifyCssMathType(tok.raw) === "num") {
        if (hasWeight) return undefined
        hasWeight = true
        idx++
        continue
      }
      break
    }
    const usedSlots = (hasStyle ? 1 : 0) + (hasVariant ? 1 : 0) + (hasWeight ? 1 : 0) + (hasStretch ? 1 : 0) +
      normalCount
    if (usedSlots > 4 || idx >= tokens.length) return undefined
    const sizeTok = tokens[idx]!
    if (sizeTok.kind === "string" || sizeTok.kind === "slash" || sizeTok.kind === "comma") return undefined
    const parsedSize = parseFontSizeVal(sizeTok.raw, true, false)
    if (parsedSize === undefined) return undefined
    idx++
    if (idx < tokens.length && tokens[idx]!.kind === "slash") {
      idx++
      if (idx >= tokens.length) return undefined
      const lhTok = tokens[idx]!
      const lhValid = lhTok.kind === "ident"
        ? Str.toLowerCase(lhTok.ident) === "normal"
        : lhTok.kind === "num"
        ? Number.isFinite(lhTok.value) && lhTok.value >= 0
        : lhTok.kind === "fn"
        ? (() => {
          const mt = classifyCssMathType(lhTok.raw)
          return mt === "num" || mt === "length"
        })()
        : lhTok.kind === "other"
        ? parseFontSizeVal(lhTok.raw, true, false) !== undefined
        : false
      if (!lhValid) return undefined
      idx++
    }
    if (idx >= tokens.length) return undefined
    // Validate <font-family>: comma-separated list of (<string> | <custom-ident>+)
    let segLen = 0
    let segKind: "string" | "ident" | undefined
    let firstIdent = ""
    const finishSeg = (): boolean => {
      if (segLen === 0) return false
      if (segKind === "ident") {
        const low = Str.toLowerCase(firstIdent)
        if (segLen === 1 && (cssWideKeywords.has(low) || low === "default")) return false
        if (segLen > 1 && genericFontFamilies.has(low)) return false
      }
      segLen = 0
      segKind = undefined
      firstIdent = ""
      return true
    }
    for (let fi = idx; fi < tokens.length; fi++) {
      const ft = tokens[fi]!
      if (ft.kind === "comma") {
        if (!finishSeg()) return undefined
        continue
      }
      if (ft.kind === "string") {
        if (segLen > 0) return undefined
        segKind = "string"
        segLen = 1
        continue
      }
      if (ft.kind === "ident") {
        if (segKind === "string") return undefined
        if (segLen === 0) firstIdent = ft.ident
        segKind = "ident"
        segLen++
        continue
      }
      return undefined
    }
    if (!finishSeg()) return undefined
    return parsedSize
  }
  const findTopLevelBang = (rawVal: string): number | "invalid" => {
    let bangIdx = -1
    let depth = 0
    let i = 0
    const n = rawVal.length
    while (i < n) {
      const ch = rawVal[i]!
      if (ch === "/" && i + 1 < n && rawVal[i + 1] === "*") {
        const end = findAfter(rawVal, "*/", i + 2)
        i = end < 0 ? n : end + 2
      } else if (ch === "\"" || ch === "'") {
        const q = readCssQuotedString(rawVal, i)
        if (q === undefined) return "invalid"
        i = q.end
      } else if (ch === "\\" && i + 1 < n) {
        const hex = /^[0-9a-fA-F]{1,6}(?:\r\n|[ \t\r\n\f])?/.exec(Str.slice(i + 1, i + 9)(rawVal))
        i += hex !== null ? 1 + hex[0].length : 2
      } else if (ch === "(") {
        depth++
        i++
      } else if (ch === ")") {
        if (depth > 0) depth--
        i++
      } else if (ch === "!" && depth === 0) {
        if (bangIdx >= 0) return "invalid"
        bangIdx = i
        i++
      } else {
        i++
      }
    }
    return bangIdx
  }
  const applyCssDeclBlock = (
    cssBlock: string,
    inline: number,
    spec: readonly [ids: number, cls: number, types: number]
  ): void => {
    for (const decl of splitCssDeclarations(cssBlock)) {
      const colon = Str.indexOf(":")(decl)
      if (Option.isNone(colon)) continue
      const propRaw = unescapeCssIdent(trimCssSep(Str.slice(0, colon.value)(decl)))
      if (propRaw === undefined) continue
      const prop = Str.toLowerCase(propRaw)
      if (prop !== "width" && prop !== "height" && prop !== "all" && prop !== "font-size" && prop !== "font") continue
      const rawVal = trimCssSep(Str.slice(colon.value + 1)(decl))
      const bang = findTopLevelBang(rawVal)
      if (bang === "invalid") continue
      let imp = 0
      let valStr = rawVal
      if (bang >= 0) {
        const impRaw = unescapeCssIdent(trimCssSep(Str.slice(bang + 1)(rawVal)))
        if (impRaw === undefined || Str.toLowerCase(impRaw) !== "important") continue
        imp = 1
        valStr = trimCssSep(Str.slice(0, bang)(rawVal))
      }
      const kwId = readCssIdent(valStr, 0)
      const kw = kwId !== undefined && kwId.end === valStr.length ? Str.toLowerCase(kwId.ident) : ""
      const prio: CssPrio = [imp, inline, spec[0], spec[1], spec[2], declOrder++]
      if (prop === "all") {
        if (kw === "initial" || kw === "unset" || kw === "inherit" || kw === "revert" || kw === "revert-layer") {
          if (prioGe(prio, styleWPrio)) {
            styleW = "auto"
            styleWRaw = undefined
            styleWPrio = prio
          }
          if (prioGe(prio, styleHPrio)) {
            styleH = "auto"
            styleHRaw = undefined
            styleHPrio = prio
          }
          if (prioGe(prio, styleFontSizePrio)) {
            styleFontSize = "unknown"
            styleFontSizePrio = prio
          }
        }
        continue
      }
      if (prop === "font-size" || prop === "font") {
        const parsedFs = prop === "font-size" ? parseFontSizeVal(valStr) : parseFontShorthandSize(valStr)
        if (parsedFs !== undefined && prioGe(prio, styleFontSizePrio)) {
          styleFontSize = parsedFs
          styleFontSizePrio = prio
        }
        continue
      }
      let isRelative = false
      const relNum = /^\+?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?/i.exec(valStr)
      if (relNum !== null) {
        const unitRest = Str.slice(relNum[0].length)(valStr)
        if (unitRest === "%") {
          isRelative = true
        } else {
          const uId = readCssIdent(unitRest, 0)
          if (uId !== undefined && uId.end === unitRest.length) {
            isRelative = cssRelativeLengthUnits.has(Str.toLowerCase(uId.ident))
          }
        }
      }
      const parsedVal: number | "auto" | undefined =
        isRelative || kw === "auto" || kw === "initial" || kw === "unset" || kw === "inherit" ||
          kw === "revert" || kw === "revert-layer"
          ? "auto"
          : svgLengthPx(valStr) ?? evalCssMathPx(valStr)
      if (parsedVal === undefined) continue
      if (prop === "width") {
        if (prioGe(prio, styleWPrio)) {
          styleW = parsedVal
          styleWRaw = parsedVal === "auto" ? valStr : undefined
          styleWPrio = prio
        }
      } else if (prioGe(prio, styleHPrio)) {
        styleH = parsedVal
        styleHRaw = parsedVal === "auto" ? valStr : undefined
        styleHPrio = prio
      }
    }
  }
  const stripCssComments = (s: string, replacement: string): string => {
    const out: Array<string> = []
    let i = 0
    const n = s.length
    while (i < n) {
      const ch = s[i]!
      if (ch === "/" && i + 1 < n && s[i + 1] === "*") {
        const end = findAfter(s, "*/", i + 2)
        if (end < 0) break
        if (replacement !== "") out.push(replacement)
        i = end + 2
      } else if (ch === "\"" || ch === "'") {
        const q = ch
        out.push(q)
        i++
        while (i < n) {
          const c = s[i]!
          out.push(c)
          i++
          if (c === "\\" && i < n) {
            out.push(s[i]!)
            i++
          } else if (c === q) break
        }
      } else {
        out.push(ch)
        i++
      }
    }
    return Arr.join(out, "")
  }
  const matchesCssMedia = (mediaRaw: string): boolean => {
    const cleaned = trimCssSep(stripCssComments(mediaRaw, " "))
    if (cleaned === "") return true
    for (const part of Str.split(",")(cleaned)) {
      const q = Str.replace(/[ \t\r\n\f]+/g, " ")(Str.toLowerCase(trimCssSep(part)))
      if (q === "" || q === "all" || q === "only all" || q === "screen" || q === "only screen") return true
      if (q === "not print" || q === "not speech") return true
    }
    return false
  }
  const readBalancedParens = (
    s: string,
    openIdx: number
  ): { readonly inner: string; readonly end: number } | undefined => {
    const n = s.length
    if (openIdx >= n || s[openIdx] !== "(") return undefined
    let j = openIdx + 1
    let depth = 1
    while (j < n && depth > 0) {
      const c = s[j]!
      if (c === "\\" && j + 1 < n) {
        j += 2
      } else if (c === "/" && j + 1 < n && s[j + 1] === "*") {
        const end = findAfter(s, "*/", j + 2)
        j = end < 0 ? n : end + 2
      } else if (c === "\"" || c === "'") {
        const q = c
        j++
        while (j < n) {
          const sc = s[j]!
          j++
          if (sc === "\\" && j < n) j++
          else if (sc === q) break
        }
      } else {
        if (c === "(") depth++
        else if (c === ")") depth--
        j++
      }
    }
    if (depth !== 0) return undefined
    return { inner: Str.slice(openIdx + 1, j - 1)(s), end: j }
  }
  const svgRootNsPrefixes: Record<string, string> = { xml: "http://www.w3.org/XML/1998/namespace" }
  for (const [k, v] of svgAttrs.entries()) {
    if (Str.startsWith("xmlns:")(k)) svgRootNsPrefixes[Str.slice(6)(k)] = v
  }
  interface SvgDomNode {
    readonly tag: string
    ns: string
    readonly nsPrefixes: Readonly<Record<string, string>>
    readonly id: string | undefined
    readonly classes: ReadonlySet<string>
    readonly attrs: ReadonlyMap<string, string>
    readonly parent: SvgDomNode | undefined
    readonly children: Array<SvgDomNode>
    closed: boolean
    hasText: boolean
    hasNonWsText: boolean
    readonly dirItems: Array<SvgDomNode | "ltr" | "rtl">
    childrenTruncated: boolean
  }
  const svgDomRoot: SvgDomNode = {
    tag: "svg",
    ns: svgAttrs.get("xmlns") ?? "http://www.w3.org/2000/svg",
    nsPrefixes: svgRootNsPrefixes,
    id: svgId,
    classes: svgClasses,
    attrs: svgAttrs,
    parent: undefined,
    children: [],
    closed: false,
    hasText: false,
    hasNonWsText: false,
    dirItems: [],
    childrenTruncated: false
  }
  const svgDomNodes: Array<SvgDomNode> = []
  let svgDomTruncated = false
  const asciiLower = (s: string): string => {
    const out: Array<string> = []
    for (let k = 0; k < s.length; k++) {
      const ch = s[k]!
      out.push(ch >= "A" && ch <= "Z" ? Str.toLowerCase(ch) : ch)
    }
    return Arr.join(out, "")
  }
  const parseAnPlusB = (raw: string): readonly [number, number] | undefined => {
    const n = raw.length
    let i = 0
    const skip = (): void => {
      while (i < n) {
        if (isCssWs(raw[i]!)) i++
        else if (raw[i] === "/" && i + 1 < n && raw[i + 1] === "*") {
          const end = findAfter(raw, "*/", i + 2)
          i = end < 0 ? n : end + 2
        } else break
      }
    }
    const skipCommentsOnly = (): void => {
      while (i + 1 < n && raw[i] === "/" && raw[i + 1] === "*") {
        const end = findAfter(raw, "*/", i + 2)
        i = end < 0 ? n : end + 2
      }
    }
    const readUnsignedInt = (): number | undefined => {
      const m = /^\d+/.exec(Str.slice(i)(raw))
      if (m === null) return undefined
      i += m[0].length
      return Number(m[0])
    }
    const parseTrailingB = (a: number, pendingSign?: number): readonly [number, number] | undefined => {
      skip()
      if (pendingSign !== undefined) {
        const bVal = readUnsignedInt()
        if (bVal === undefined) return undefined
        skip()
        return i === n ? [a, pendingSign * bVal] : undefined
      }
      if (i === n) return [a, 0]
      const signCh = raw[i]!
      if (signCh !== "+" && signCh !== "-") return undefined
      const sign = signCh === "-" ? -1 : 1
      i++
      skip()
      const bVal = readUnsignedInt()
      if (bVal === undefined) return undefined
      skip()
      return i === n ? [a, sign * bVal] : undefined
    }
    skip()
    if (i >= n) return undefined
    const ch = raw[i]!
    // Leading ident (odd, even, n, -n, n-, -n-, n-B, -n-B, or escaped e.g. \6f dd)
    if (/[a-zA-Z_-]/.test(ch) || ch === "\\" || ch > "\u007f") {
      if (ch === "-" && i + 1 < n && raw[i + 1]! >= "0" && raw[i + 1]! <= "9") {
        // Signed negative integer or -An+B (handled below)
      } else {
        const id = readCssIdent(raw, i)
        if (id === undefined) return undefined
        i = id.end
        const low = Str.toLowerCase(id.ident)
        if (low === "odd") {
          skip()
          return i === n ? [2, 1] : undefined
        }
        if (low === "even") {
          skip()
          return i === n ? [2, 0] : undefined
        }
        if (low === "n") return parseTrailingB(1)
        if (low === "-n") return parseTrailingB(-1)
        if (low === "n-") return parseTrailingB(1, -1)
        if (low === "-n-") return parseTrailingB(-1, -1)
        const nDash = /^(-?)n-(\d+)$/.exec(low)
        if (nDash !== null) {
          skip()
          return i === n ? [nDash[1] === "-" ? -1 : 1, -Number(nDash[2]!)] : undefined
        }
        return undefined
      }
    }
    // Leading '+' followed directly (or after comments) by 'n' or escaped '\6e'
    if (ch === "+") {
      const saved = i
      i++
      skipCommentsOnly()
      if (i < n && (/[a-zA-Z_]/.test(raw[i]!) || raw[i] === "\\")) {
        const id = readCssIdent(raw, i)
        if (id === undefined) return undefined
        i = id.end
        const low = Str.toLowerCase(id.ident)
        if (low === "n") return parseTrailingB(1)
        if (low === "n-") return parseTrailingB(1, -1)
        const nDash = /^n-(\d+)$/.exec(low)
        if (nDash !== null) {
          skip()
          return i === n ? [1, -Number(nDash[1]!)] : undefined
        }
        return undefined
      }
      i = saved
    }
    // Signed integer or dimension <signed-int>n / <signed-int>n- / <signed-int>n-<uint>
    let sign = 1
    if (ch === "+" || ch === "-") {
      sign = ch === "-" ? -1 : 1
      i++
    }
    const num = readUnsignedInt()
    if (num === undefined) return undefined
    if (i < n && (/[a-zA-Z_]/.test(raw[i]!) || raw[i] === "\\")) {
      const unitId = readCssIdent(raw, i)
      if (unitId === undefined) return undefined
      i = unitId.end
      const uLow = Str.toLowerCase(unitId.ident)
      if (uLow === "n") return parseTrailingB(sign * num)
      if (uLow === "n-") return parseTrailingB(sign * num, -1)
      const nDash = /^n-(\d+)$/.exec(uLow)
      if (nDash !== null) {
        skip()
        return i === n ? [sign * num, -Number(nDash[1]!)] : undefined
      }
      return undefined
    }
    skip()
    return i === n ? [0, sign * num] : undefined
  }
  const matchesAnPlusB = (ab: readonly [number, number], idx: number): boolean => {
    const [a, b] = ab
    if (a === 0) return b === idx
    const diff = idx - b
    return diff % a === 0 && diff / a >= 0
  }
  const matchesAnPlusBOne = (ab: readonly [number, number]): boolean => matchesAnPlusB(ab, 1)
  const splitNthOf = (inner: string): { readonly anb: string; readonly ofSel: string | undefined } => {
    let i = 0
    const n = inner.length
    let afterSep = false
    while (i < n) {
      const ch = inner[i]!
      if (ch === "/" && i + 1 < n && inner[i + 1] === "*") {
        const end = findAfter(inner, "*/", i + 2)
        i = end < 0 ? n : end + 2
        afterSep = true
      } else if (isCssWs(ch)) {
        i++
        afterSep = true
      } else if (afterSep && (/[a-zA-Z_-]/.test(ch) || ch === "\\")) {
        const id = readCssIdent(inner, i)
        if (id !== undefined && Str.toLowerCase(id.ident) === "of") {
          return { anb: Str.slice(0, i)(inner), ofSel: Str.slice(id.end)(inner) }
        }
        i = id !== undefined ? id.end : i + 1
        afterSep = false
      } else {
        i++
        afterSep = false
      }
    }
    return { anb: inner, ofSel: undefined }
  }
  const parseAttrSelector = (
    s: string,
    openIdx: number,
    cssNsPrefixes: ReadonlyMap<string, string>
  ):
    | {
      readonly end: number
      readonly name: string
      readonly op: string | undefined
      readonly val: string | undefined
      readonly ci: boolean
      readonly nsMode: "none" | "any" | "prefix"
      readonly nsUri: string | undefined
    }
    | undefined =>
  {
    const n = s.length
    if (openIdx >= n || s[openIdx] !== "[") return undefined
    let j = openIdx + 1
    const skipWs = (): void => {
      while (j < n) {
        if (isCssWs(s[j]!)) j++
        else if (s[j] === "/" && j + 1 < n && s[j + 1] === "*") {
          const end = findAfter(s, "*/", j + 2)
          j = end < 0 ? n : end + 2
        } else break
      }
    }
    const skipComm = (k: number): number => {
      let c = k
      while (c + 1 < n && s[c] === "/" && s[c + 1] === "*") {
        const end = findAfter(s, "*/", c + 2)
        if (end < 0) return n
        c = end + 2
      }
      return c
    }
    skipWs()
    if (j >= n || s[j] === "]") return undefined
    let name: string
    let nsMode: "none" | "any" | "prefix" = "none"
    let nsUri: string | undefined
    if (s[j] === "*") {
      const afterStar = skipComm(j + 1)
      if (afterStar >= n || s[afterStar] !== "|") return undefined
      const loc = readCssIdent(s, skipComm(afterStar + 1))
      if (loc === undefined) return undefined
      name = loc.ident
      nsMode = "any"
      j = loc.end
    } else if (s[j] === "|") {
      const loc = readCssIdent(s, skipComm(j + 1))
      if (loc === undefined) return undefined
      name = loc.ident
      j = loc.end
    } else {
      const attrId = readCssIdent(s, j)
      if (attrId === undefined) return undefined
      const afterId = skipComm(attrId.end)
      if (afterId < n && s[afterId] === "|" && s[afterId + 1] !== "=") {
        const uri = cssNsPrefixes.get(attrId.ident)
        if (uri === undefined) return undefined
        const loc = readCssIdent(s, skipComm(afterId + 1))
        if (loc === undefined) return undefined
        name = loc.ident
        nsMode = "prefix"
        nsUri = uri
        j = loc.end
      } else {
        name = attrId.ident
        j = attrId.end
      }
    }
    skipWs()
    if (j < n && s[j] === "]") {
      return { end: j + 1, name, op: undefined, val: undefined, ci: false, nsMode, nsUri }
    }
    let op: string | undefined
    if (j < n && s[j] === "=") {
      op = "="
      j++
    } else if (
      j + 1 < n && (s[j] === "~" || s[j] === "|" || s[j] === "^" || s[j] === "$" || s[j] === "*") && s[j + 1] === "="
    ) {
      op = Str.slice(j, j + 2)(s)
      j += 2
    } else {
      return undefined
    }
    skipWs()
    if (j >= n) return undefined
    let val: string | undefined
    if (s[j] === "\"" || s[j] === "'") {
      const q = s[j]!
      j++
      const parts: Array<string> = []
      let closedQ = false
      while (j < n) {
        const sc = s[j]!
        if (sc === "\n" || sc === "\r" || sc === "\f") return undefined
        j++
        if (sc === "\\") {
          if (j >= n) return undefined
          const next = s[j]!
          if (next === "\r" && j + 1 < n && s[j + 1] === "\n") {
            j += 2
          } else if (next === "\n" || next === "\r" || next === "\f") {
            j++
          } else {
            const hexMatch = /^[0-9a-fA-F]{1,6}/.exec(Str.slice(j, j + 6)(s))
            if (hexMatch !== null) {
              const cp = Number.parseInt(hexMatch[0], 16)
              parts.push(
                cp > 0 && cp <= 0x10ffff && !Num.between(cp, { minimum: 0xd800, maximum: 0xdfff })
                  ? String.fromCodePoint(cp)
                  : "\ufffd"
              )
              j += hexMatch[0].length
              if (j < n && s[j] === "\r" && j + 1 < n && s[j + 1] === "\n") j += 2
              else if (j < n && isCssWs(s[j]!)) j++
            } else {
              parts.push(next)
              j++
            }
          }
        } else if (sc === q) {
          closedQ = true
          break
        } else {
          parts.push(sc)
        }
      }
      if (!closedQ) return undefined
      val = Arr.join(parts, "")
    } else {
      const vId = readCssIdent(s, j)
      if (vId === undefined) return undefined
      val = vId.ident
      j = vId.end
    }
    skipWs()
    let ci = false
    if (j < n && s[j] !== "]") {
      const flag = readCssIdent(s, j)
      if (flag === undefined) return undefined
      const fl = Str.toLowerCase(flag.ident)
      if (fl !== "i" && fl !== "s") return undefined
      ci = fl === "i"
      j = flag.end
      skipWs()
    }
    if (j >= n || s[j] !== "]") return undefined
    return { end: j + 1, name, op, val, ci, nsMode, nsUri }
  }
  const matchAttrVal = (actual: string, op: string | undefined, val: string | undefined, ci: boolean): boolean => {
    if (op === undefined) return true
    const a = ci ? asciiLower(actual) : actual
    const v = ci ? asciiLower(val ?? "") : (val ?? "")
    if (op === "=") return a === v
    if (op === "~=") {
      return v !== "" && !/[ \t\r\n\f]/.test(v) && Arr.some(Str.split(/[ \t\r\n\f]+/)(a), (p) => p === v)
    }
    if (op === "|=") return a === v || Str.startsWith(`${v}-`)(a)
    if (op === "^=") return v !== "" && Str.startsWith(v)(a)
    if (op === "$=") return v !== "" && Str.endsWith(v)(a)
    if (op === "*=") return v !== "" && Str.includes(v)(a)
    return false
  }
  const matchAttrSelectorOn = (
    nodeAttrs: ReadonlyMap<string, string>,
    parsed: {
      readonly name: string
      readonly op: string | undefined
      readonly val: string | undefined
      readonly ci: boolean
      readonly nsMode: "none" | "any" | "prefix"
      readonly nsUri: string | undefined
    },
    nsPrefixes: Readonly<Record<string, string>>
  ): boolean => {
    if (parsed.nsMode === "none") {
      const actual = nodeAttrs.get(parsed.name)
      return actual !== undefined && matchAttrVal(actual, parsed.op, parsed.val, parsed.ci)
    }
    for (const [k, actual] of nodeAttrs.entries()) {
      const colonIdx = Str.indexOf(":")(k)
      if (Option.isNone(colonIdx)) {
        if (parsed.nsMode === "any" && k === parsed.name && matchAttrVal(actual, parsed.op, parsed.val, parsed.ci)) {
          return true
        }
      } else {
        const pfx = Str.slice(0, colonIdx.value)(k)
        const loc = Str.slice(colonIdx.value + 1)(k)
        if (loc !== parsed.name) continue
        if (parsed.nsMode === "any" || nsPrefixes[pfx] === parsed.nsUri) {
          if (matchAttrVal(actual, parsed.op, parsed.val, parsed.ci)) return true
        }
      }
    }
    return false
  }
  const matchAttrSelector = (parsed: {
    readonly name: string
    readonly op: string | undefined
    readonly val: string | undefined
    readonly ci: boolean
    readonly nsMode: "none" | "any" | "prefix"
    readonly nsUri: string | undefined
  }): boolean => matchAttrSelectorOn(svgAttrs, parsed, svgRootNsPrefixes)
  const getNodeLang = (node: SvgDomNode): string | undefined => {
    let cur: SvgDomNode | undefined = node
    while (cur !== undefined) {
      let xmlLang: string | undefined
      for (const [k, v] of cur.attrs.entries()) {
        const colonIdx = Str.indexOf(":")(k)
        if (Option.isSome(colonIdx)) {
          const pfx = Str.slice(0, colonIdx.value)(k)
          const loc = Str.slice(colonIdx.value + 1)(k)
          if (loc === "lang" && cur.nsPrefixes[pfx] === "http://www.w3.org/XML/1998/namespace") {
            xmlLang = v
            break
          }
        }
      }
      if (xmlLang !== undefined) return xmlLang
      const plainLang = cur.attrs.get("lang")
      if (plainLang !== undefined) return plainLang
      cur = cur.parent
    }
    return undefined
  }
  const matchLangRange = (elemLang: string, rangeRaw: string): boolean => {
    const lang = asciiLower(trimCssSep(elemLang))
    const range = asciiLower(trimCssSep(rangeRaw))
    if (lang === "" || range === "") return false
    if (range === "*") return true
    const lParts = Str.split("-")(lang)
    const rParts = Str.split("-")(range)
    if (rParts[0] !== "*" && rParts[0] !== lParts[0]) return false
    let li = 1
    let ri = 1
    while (ri < rParts.length) {
      const rp = rParts[ri]!
      if (rp === "*") {
        ri++
        continue
      }
      if (li >= lParts.length) return false
      if (lParts[li] === rp) {
        li++
        ri++
      } else if (lParts[li]!.length === 1) {
        return false
      } else {
        li++
      }
    }
    return true
  }
  const readCssQuotedString = (
    s: string,
    start: number
  ): { readonly value: string; readonly end: number } | undefined => {
    const n = s.length
    if (start >= n || (s[start] !== "\"" && s[start] !== "'")) return undefined
    const q = s[start]!
    let j = start + 1
    const parts: Array<string> = []
    let closedQ = false
    while (j < n) {
      const sc = s[j]!
      if (sc === "\n" || sc === "\r" || sc === "\f") return undefined
      j++
      if (sc === "\\") {
        if (j >= n) return undefined
        const next = s[j]!
        if (next === "\r" && j + 1 < n && s[j + 1] === "\n") {
          j += 2
        } else if (next === "\n" || next === "\r" || next === "\f") {
          j++
        } else {
          const hexMatch = /^[0-9a-fA-F]{1,6}/.exec(Str.slice(j, j + 6)(s))
          if (hexMatch !== null) {
            const cp = Number.parseInt(hexMatch[0], 16)
            parts.push(
              cp > 0 && cp <= 0x10ffff && !Num.between(cp, { minimum: 0xd800, maximum: 0xdfff })
                ? String.fromCodePoint(cp)
                : "\ufffd"
            )
            j += hexMatch[0].length
            if (j < n && s[j] === "\r" && j + 1 < n && s[j + 1] === "\n") j += 2
            else if (j < n && isCssWs(s[j]!)) j++
          } else {
            parts.push(next)
            j++
          }
        }
      } else if (sc === q) {
        closedQ = true
        break
      } else {
        parts.push(sc)
      }
    }
    return closedQ ? { value: Arr.join(parts, ""), end: j } : undefined
  }
  const parseLangRanges = (inner: string): ReadonlyArray<string> | undefined => {
    const n = inner.length
    let i = 0
    const skipWsComm = (): void => {
      while (i < n) {
        if (isCssWs(inner[i]!)) i++
        else if (inner[i] === "/" && i + 1 < n && inner[i + 1] === "*") {
          const end = findAfter(inner, "*/", i + 2)
          i = end < 0 ? n : end + 2
        } else break
      }
    }
    const ranges: Array<string> = []
    skipWsComm()
    if (i >= n) return undefined
    while (i < n) {
      let range: string
      if (inner[i] === "\"" || inner[i] === "'") {
        const str = readCssQuotedString(inner, i)
        if (str === undefined) return undefined
        range = str.value
        i = str.end
      } else {
        const id = readCssIdent(inner, i)
        if (id === undefined) return undefined
        range = id.ident
        i = id.end
      }
      ranges.push(range)
      skipWsComm()
      if (i < n) {
        if (inner[i] !== ",") return undefined
        i++
        skipWsComm()
        if (i >= n) return undefined
      }
    }
    return ranges.length > 0 ? ranges : undefined
  }
  const matchesLangSelector = (node: SvgDomNode, inner: string): boolean => {
    const ranges = parseLangRanges(inner)
    if (ranges === undefined) return false
    const elemLang = getNodeLang(node)
    if (elemLang === undefined || trimCssSep(elemLang) === "") return false
    for (const range of ranges) {
      if (matchLangRange(elemLang, range)) return true
    }
    return false
  }
  const isSvgLink = (node: SvgDomNode): boolean => {
    if (node.ns === "http://www.w3.org/2000/svg" && node.tag === "a") {
      if (node.attrs.has("href")) return true
      for (const k of node.attrs.keys()) {
        const colonIdx = Str.indexOf(":")(k)
        if (Option.isSome(colonIdx)) {
          const pfx = Str.slice(0, colonIdx.value)(k)
          const loc = Str.slice(colonIdx.value + 1)(k)
          if (loc === "href" && node.nsPrefixes[pfx] === "http://www.w3.org/1999/xlink") return true
        }
      }
      return false
    }
    if (node.ns === "http://www.w3.org/1999/xhtml" && (node.tag === "a" || node.tag === "area")) {
      return node.attrs.has("href")
    }
    return false
  }
  const parseDirArg = (inner: string): string | undefined => {
    const n = inner.length
    let i = 0
    const skipWsComm = (): void => {
      while (i < n) {
        if (isCssWs(inner[i]!)) i++
        else if (inner[i] === "/" && i + 1 < n && inner[i + 1] === "*") {
          const end = findAfter(inner, "*/", i + 2)
          i = end < 0 ? n : end + 2
        } else break
      }
    }
    skipWsComm()
    if (i >= n) return undefined
    const id = readCssIdent(inner, i)
    if (id === undefined) return undefined
    i = id.end
    skipWsComm()
    return i === n ? Str.toLowerCase(id.ident) : undefined
  }
  // Exact Unicode 16.0.0 DerivedBidiClass (runtime-independent, including @missing defaults)
  const rtlStrongRe = new RegExp(
    "[" +
      "\\u0590\\u05be\\u05c0\\u05c3\\u05c6\\u05c8-\\u05ff\\u0608\\u060b\\u060d\\u061b-\\u064a" +
      "\\u066d-\\u066f\\u0671-\\u06d5\\u06e5\\u06e6\\u06ee\\u06ef\\u06fa-\\u0710\\u0712-\\u072f" +
      "\\u074b-\\u07a5\\u07b1-\\u07ea\\u07f4\\u07f5\\u07fa-\\u07fc\\u07fe-\\u0815\\u081a\\u0824" +
      "\\u0828\\u082e-\\u0858\\u085c-\\u088f\\u0892-\\u0896\\u08a0-\\u08c9\\u200f\\ufb1d" +
      "\\ufb1f-\\ufb28\\ufb2a-\\ufd3d\\ufd50-\\ufdce\\ufdf0-\\ufdfc\\ufe70-\\ufefe" +
      "\\u{10800}-\\u{1091e}\\u{10920}-\\u{10a00}\\u{10a04}\\u{10a07}-\\u{10a0b}\\u{10a10}-\\u{10a37}" +
      "\\u{10a3b}-\\u{10a3e}\\u{10a40}-\\u{10ae4}\\u{10ae7}-\\u{10b38}\\u{10b40}-\\u{10d23}" +
      "\\u{10d28}-\\u{10d2f}\\u{10d3a}-\\u{10d3f}\\u{10d4a}-\\u{10d68}\\u{10d6f}-\\u{10e5f}" +
      "\\u{10e7f}-\\u{10eaa}\\u{10ead}-\\u{10efb}\\u{10f00}-\\u{10f45}\\u{10f51}-\\u{10f81}" +
      "\\u{10f86}-\\u{10fff}\\u{1e800}-\\u{1e8cf}\\u{1e8d7}-\\u{1e943}\\u{1e94b}-\\u{1eeef}" +
      "\\u{1eef2}-\\u{1efff}" +
      "]",
    "u"
  )
  const nonStrongBidiRe = new RegExp(
    "[" +
      "\\u0000-\\u0040\\u005b-\\u0060\\u007b-\\u00a9\\u00ab-\\u00b4\\u00b6-\\u00b9\\u00bb-\\u00bf" +
      "\\u00d7\\u00f7\\u02b9\\u02ba\\u02c2-\\u02cf\\u02d2-\\u02df\\u02e5-\\u02ed\\u02ef-\\u036f" +
      "\\u0374\\u0375\\u037e\\u0384\\u0385\\u0387\\u03f6\\u0483-\\u0489\\u058a\\u058d-\\u058f" +
      "\\u0591-\\u05bd\\u05bf\\u05c1\\u05c2\\u05c4\\u05c5\\u05c7\\u0600-\\u0607\\u0609\\u060a\\u060c" +
      "\\u060e-\\u061a\\u064b-\\u066c\\u0670\\u06d6-\\u06e4\\u06e7-\\u06ed\\u06f0-\\u06f9\\u0711" +
      "\\u0730-\\u074a\\u07a6-\\u07b0\\u07eb-\\u07f3\\u07f6-\\u07f9\\u07fd\\u0816-\\u0819" +
      "\\u081b-\\u0823\\u0825-\\u0827\\u0829-\\u082d\\u0859-\\u085b\\u0890\\u0891\\u0897-\\u089f" +
      "\\u08ca-\\u0902\\u093a\\u093c\\u0941-\\u0948\\u094d\\u0951-\\u0957\\u0962\\u0963\\u0981\\u09bc" +
      "\\u09c1-\\u09c4\\u09cd\\u09e2\\u09e3\\u09f2\\u09f3\\u09fb\\u09fe\\u0a01\\u0a02\\u0a3c" +
      "\\u0a41\\u0a42\\u0a47\\u0a48\\u0a4b-\\u0a4d\\u0a51\\u0a70\\u0a71\\u0a75\\u0a81\\u0a82\\u0abc" +
      "\\u0ac1-\\u0ac5\\u0ac7\\u0ac8\\u0acd\\u0ae2\\u0ae3\\u0af1\\u0afa-\\u0aff\\u0b01\\u0b3c\\u0b3f" +
      "\\u0b41-\\u0b44\\u0b4d\\u0b55\\u0b56\\u0b62\\u0b63\\u0b82\\u0bc0\\u0bcd\\u0bf3-\\u0bfa\\u0c00" +
      "\\u0c04\\u0c3c\\u0c3e-\\u0c40\\u0c46-\\u0c48\\u0c4a-\\u0c4d\\u0c55\\u0c56\\u0c62\\u0c63" +
      "\\u0c78-\\u0c7e\\u0c81\\u0cbc\\u0ccc\\u0ccd\\u0ce2\\u0ce3\\u0d00\\u0d01\\u0d3b\\u0d3c" +
      "\\u0d41-\\u0d44\\u0d4d\\u0d62\\u0d63\\u0d81\\u0dca\\u0dd2-\\u0dd4\\u0dd6\\u0e31\\u0e34-\\u0e3a" +
      "\\u0e3f\\u0e47-\\u0e4e\\u0eb1\\u0eb4-\\u0ebc\\u0ec8-\\u0ece\\u0f18\\u0f19\\u0f35\\u0f37" +
      "\\u0f39-\\u0f3d\\u0f71-\\u0f7e\\u0f80-\\u0f84\\u0f86\\u0f87\\u0f8d-\\u0f97\\u0f99-\\u0fbc" +
      "\\u0fc6\\u102d-\\u1030\\u1032-\\u1037\\u1039\\u103a\\u103d\\u103e\\u1058\\u1059\\u105e-\\u1060" +
      "\\u1071-\\u1074\\u1082\\u1085\\u1086\\u108d\\u109d\\u135d-\\u135f\\u1390-\\u1399\\u1400\\u1680" +
      "\\u169b\\u169c\\u1712-\\u1714\\u1732\\u1733\\u1752\\u1753\\u1772\\u1773\\u17b4\\u17b5" +
      "\\u17b7-\\u17bd\\u17c6\\u17c9-\\u17d3\\u17db\\u17dd\\u17f0-\\u17f9\\u1800-\\u180f" +
      "\\u1885\\u1886\\u18a9\\u1920-\\u1922\\u1927\\u1928\\u1932\\u1939-\\u193b\\u1940\\u1944\\u1945" +
      "\\u19de-\\u19ff\\u1a17\\u1a18\\u1a1b\\u1a56\\u1a58-\\u1a5e\\u1a60\\u1a62\\u1a65-\\u1a6c" +
      "\\u1a73-\\u1a7c\\u1a7f\\u1ab0-\\u1ace\\u1b00-\\u1b03\\u1b34\\u1b36-\\u1b3a\\u1b3c\\u1b42" +
      "\\u1b6b-\\u1b73\\u1b80\\u1b81\\u1ba2-\\u1ba5\\u1ba8\\u1ba9\\u1bab-\\u1bad\\u1be6\\u1be8\\u1be9" +
      "\\u1bed\\u1bef-\\u1bf1\\u1c2c-\\u1c33\\u1c36\\u1c37\\u1cd0-\\u1cd2\\u1cd4-\\u1ce0" +
      "\\u1ce2-\\u1ce8\\u1ced\\u1cf4\\u1cf8\\u1cf9\\u1dc0-\\u1dff\\u1fbd\\u1fbf-\\u1fc1" +
      "\\u1fcd-\\u1fcf\\u1fdd-\\u1fdf\\u1fed-\\u1fef\\u1ffd\\u1ffe\\u2000-\\u200d\\u2010-\\u2070" +
      "\\u2074-\\u207e\\u2080-\\u208e\\u20a0-\\u20f0\\u2100\\u2101\\u2103-\\u2106\\u2108\\u2109" +
      "\\u2114\\u2116-\\u2118\\u211e-\\u2123\\u2125\\u2127\\u2129\\u212e\\u213a\\u213b\\u2140-\\u2144" +
      "\\u214a-\\u214d\\u2150-\\u215f\\u2189-\\u218b\\u2190-\\u2335\\u237b-\\u2394\\u2396-\\u2429" +
      "\\u2440-\\u244a\\u2460-\\u249b\\u24ea-\\u26ab\\u26ad-\\u27ff\\u2900-\\u2b73\\u2b76-\\u2b95" +
      "\\u2b97-\\u2bff\\u2ce5-\\u2cea\\u2cef-\\u2cf1\\u2cf9-\\u2cff\\u2d7f\\u2de0-\\u2e5d" +
      "\\u2e80-\\u2e99\\u2e9b-\\u2ef3\\u2f00-\\u2fd5\\u2ff0-\\u3004\\u3008-\\u3020\\u302a-\\u302d" +
      "\\u3030\\u3036\\u3037\\u303d-\\u303f\\u3099-\\u309c\\u30a0\\u30fb\\u31c0-\\u31e5\\u31ef" +
      "\\u321d\\u321e\\u3250-\\u325f\\u327c-\\u327e\\u32b1-\\u32bf\\u32cc-\\u32cf\\u3377-\\u337a" +
      "\\u33de\\u33df\\u33ff\\u4dc0-\\u4dff\\ua490-\\ua4c6\\ua60d-\\ua60f\\ua66f-\\ua67f" +
      "\\ua69e\\ua69f\\ua6f0\\ua6f1\\ua700-\\ua721\\ua788\\ua802\\ua806\\ua80b\\ua825\\ua826" +
      "\\ua828-\\ua82c\\ua838\\ua839\\ua874-\\ua877\\ua8c4\\ua8c5\\ua8e0-\\ua8f1\\ua8ff" +
      "\\ua926-\\ua92d\\ua947-\\ua951\\ua980-\\ua982\\ua9b3\\ua9b6-\\ua9b9\\ua9bc\\ua9bd\\ua9e5" +
      "\\uaa29-\\uaa2e\\uaa31\\uaa32\\uaa35\\uaa36\\uaa43\\uaa4c\\uaa7c\\uaab0\\uaab2-\\uaab4" +
      "\\uaab7\\uaab8\\uaabe\\uaabf\\uaac1\\uaaec\\uaaed\\uaaf6\\uab6a\\uab6b\\uabe5\\uabe8\\uabed" +
      "\\ufb1e\\ufb29\\ufd3e-\\ufd4f\\ufdcf-\\ufdef\\ufdfd-\\ufe19\\ufe20-\\ufe52\\ufe54-\\ufe66" +
      "\\ufe68-\\ufe6b\\ufeff\\uff01-\\uff20\\uff3b-\\uff40\\uff5b-\\uff65\\uffe0-\\uffe6" +
      "\\uffe8-\\uffee\\ufff0-\\uffff\\u{10101}\\u{10140}-\\u{1018c}\\u{10190}-\\u{1019c}\\u{101a0}" +
      "\\u{101fd}\\u{102e0}-\\u{102fb}\\u{10376}-\\u{1037a}\\u{1091f}\\u{10a01}-\\u{10a03}" +
      "\\u{10a05}\\u{10a06}\\u{10a0c}-\\u{10a0f}\\u{10a38}-\\u{10a3a}\\u{10a3f}\\u{10ae5}\\u{10ae6}" +
      "\\u{10b39}-\\u{10b3f}\\u{10d24}-\\u{10d27}\\u{10d30}-\\u{10d39}\\u{10d40}-\\u{10d49}" +
      "\\u{10d69}-\\u{10d6e}\\u{10e60}-\\u{10e7e}\\u{10eab}\\u{10eac}\\u{10efc}-\\u{10eff}" +
      "\\u{10f46}-\\u{10f50}\\u{10f82}-\\u{10f85}\\u{11001}\\u{11038}-\\u{11046}\\u{11052}-\\u{11065}" +
      "\\u{11070}\\u{11073}\\u{11074}\\u{1107f}-\\u{11081}\\u{110b3}-\\u{110b6}\\u{110b9}\\u{110ba}" +
      "\\u{110c2}\\u{11100}-\\u{11102}\\u{11127}-\\u{1112b}\\u{1112d}-\\u{11134}\\u{11173}" +
      "\\u{11180}\\u{11181}\\u{111b6}-\\u{111be}\\u{111c9}-\\u{111cc}\\u{111cf}\\u{1122f}-\\u{11231}" +
      "\\u{11234}\\u{11236}\\u{11237}\\u{1123e}\\u{11241}\\u{112df}\\u{112e3}-\\u{112ea}" +
      "\\u{11300}\\u{11301}\\u{1133b}\\u{1133c}\\u{11340}\\u{11366}-\\u{1136c}\\u{11370}-\\u{11374}" +
      "\\u{113bb}-\\u{113c0}\\u{113ce}\\u{113d0}\\u{113d2}\\u{113e1}\\u{113e2}\\u{11438}-\\u{1143f}" +
      "\\u{11442}-\\u{11444}\\u{11446}\\u{1145e}\\u{114b3}-\\u{114b8}\\u{114ba}\\u{114bf}\\u{114c0}" +
      "\\u{114c2}\\u{114c3}\\u{115b2}-\\u{115b5}\\u{115bc}\\u{115bd}\\u{115bf}\\u{115c0}" +
      "\\u{115dc}\\u{115dd}\\u{11633}-\\u{1163a}\\u{1163d}\\u{1163f}\\u{11640}\\u{11660}-\\u{1166c}" +
      "\\u{116ab}\\u{116ad}\\u{116b0}-\\u{116b5}\\u{116b7}\\u{1171d}\\u{1171f}\\u{11722}-\\u{11725}" +
      "\\u{11727}-\\u{1172b}\\u{1182f}-\\u{11837}\\u{11839}\\u{1183a}\\u{1193b}\\u{1193c}\\u{1193e}" +
      "\\u{11943}\\u{119d4}-\\u{119d7}\\u{119da}\\u{119db}\\u{119e0}\\u{11a01}-\\u{11a06}" +
      "\\u{11a09}\\u{11a0a}\\u{11a33}-\\u{11a38}\\u{11a3b}-\\u{11a3e}\\u{11a47}\\u{11a51}-\\u{11a56}" +
      "\\u{11a59}-\\u{11a5b}\\u{11a8a}-\\u{11a96}\\u{11a98}\\u{11a99}\\u{11c30}-\\u{11c36}" +
      "\\u{11c38}-\\u{11c3d}\\u{11c92}-\\u{11ca7}\\u{11caa}-\\u{11cb0}\\u{11cb2}\\u{11cb3}" +
      "\\u{11cb5}\\u{11cb6}\\u{11d31}-\\u{11d36}\\u{11d3a}\\u{11d3c}\\u{11d3d}\\u{11d3f}-\\u{11d45}" +
      "\\u{11d47}\\u{11d90}\\u{11d91}\\u{11d95}\\u{11d97}\\u{11ef3}\\u{11ef4}\\u{11f00}\\u{11f01}" +
      "\\u{11f36}-\\u{11f3a}\\u{11f40}\\u{11f42}\\u{11f5a}\\u{11fd5}-\\u{11ff1}\\u{13440}" +
      "\\u{13447}-\\u{13455}\\u{1611e}-\\u{16129}\\u{1612d}-\\u{1612f}\\u{16af0}-\\u{16af4}" +
      "\\u{16b30}-\\u{16b36}\\u{16f4f}\\u{16f8f}-\\u{16f92}\\u{16fe2}\\u{16fe4}\\u{1bc9d}\\u{1bc9e}" +
      "\\u{1bca0}-\\u{1bca3}\\u{1cc00}-\\u{1ccd5}\\u{1ccf0}-\\u{1ccf9}\\u{1cd00}-\\u{1ceb3}" +
      "\\u{1cf00}-\\u{1cf2d}\\u{1cf30}-\\u{1cf46}\\u{1d167}-\\u{1d169}\\u{1d173}-\\u{1d182}" +
      "\\u{1d185}-\\u{1d18b}\\u{1d1aa}-\\u{1d1ad}\\u{1d1e9}\\u{1d1ea}\\u{1d200}-\\u{1d245}" +
      "\\u{1d300}-\\u{1d356}\\u{1d6c1}\\u{1d6db}\\u{1d6fb}\\u{1d715}\\u{1d735}\\u{1d74f}\\u{1d76f}" +
      "\\u{1d789}\\u{1d7a9}\\u{1d7c3}\\u{1d7ce}-\\u{1d7ff}\\u{1da00}-\\u{1da36}\\u{1da3b}-\\u{1da6c}" +
      "\\u{1da75}\\u{1da84}\\u{1da9b}-\\u{1da9f}\\u{1daa1}-\\u{1daaf}\\u{1e000}-\\u{1e006}" +
      "\\u{1e008}-\\u{1e018}\\u{1e01b}-\\u{1e021}\\u{1e023}\\u{1e024}\\u{1e026}-\\u{1e02a}\\u{1e08f}" +
      "\\u{1e130}-\\u{1e136}\\u{1e2ae}\\u{1e2ec}-\\u{1e2ef}\\u{1e2ff}\\u{1e4ec}-\\u{1e4ef}" +
      "\\u{1e5ee}\\u{1e5ef}\\u{1e8d0}-\\u{1e8d6}\\u{1e944}-\\u{1e94a}\\u{1eef0}\\u{1eef1}" +
      "\\u{1f000}-\\u{1f02b}\\u{1f030}-\\u{1f093}\\u{1f0a0}-\\u{1f0ae}\\u{1f0b1}-\\u{1f0bf}" +
      "\\u{1f0c1}-\\u{1f0cf}\\u{1f0d1}-\\u{1f0f5}\\u{1f100}-\\u{1f10f}\\u{1f12f}\\u{1f16a}-\\u{1f16f}" +
      "\\u{1f1ad}\\u{1f260}-\\u{1f265}\\u{1f300}-\\u{1f6d7}\\u{1f6dc}-\\u{1f6ec}\\u{1f6f0}-\\u{1f6fc}" +
      "\\u{1f700}-\\u{1f776}\\u{1f77b}-\\u{1f7d9}\\u{1f7e0}-\\u{1f7eb}\\u{1f7f0}\\u{1f800}-\\u{1f80b}" +
      "\\u{1f810}-\\u{1f847}\\u{1f850}-\\u{1f859}\\u{1f860}-\\u{1f887}\\u{1f890}-\\u{1f8ad}" +
      "\\u{1f8b0}-\\u{1f8bb}\\u{1f8c0}\\u{1f8c1}\\u{1f900}-\\u{1fa53}\\u{1fa60}-\\u{1fa6d}" +
      "\\u{1fa70}-\\u{1fa7c}\\u{1fa80}-\\u{1fa89}\\u{1fa8f}-\\u{1fac6}\\u{1face}-\\u{1fadc}" +
      "\\u{1fadf}-\\u{1fae9}\\u{1faf0}-\\u{1faf8}\\u{1fb00}-\\u{1fb92}\\u{1fb94}-\\u{1fbf9}" +
      "\\u{1fffe}\\u{1ffff}\\u{2fffe}\\u{2ffff}\\u{3fffe}\\u{3ffff}\\u{4fffe}\\u{4ffff}" +
      "\\u{5fffe}\\u{5ffff}\\u{6fffe}\\u{6ffff}\\u{7fffe}\\u{7ffff}\\u{8fffe}\\u{8ffff}" +
      "\\u{9fffe}\\u{9ffff}\\u{afffe}\\u{affff}\\u{bfffe}\\u{bffff}\\u{cfffe}\\u{cffff}" +
      "\\u{dfffe}-\\u{e0fff}\\u{efffe}\\u{effff}\\u{ffffe}\\u{fffff}\\u{10fffe}\\u{10ffff}" +
      "]",
    "u"
  )
  const findFirstStrongDir = (text: string): "ltr" | "rtl" | undefined => {
    for (const ch of text) {
      if (rtlStrongRe.test(ch)) return "rtl"
      if (!nonStrongBidiRe.test(ch)) return "ltr"
    }
    return undefined
  }
  const autoDirInputTypes: ReadonlySet<string> = new Set([
    "text",
    "search",
    "tel",
    "url",
    "email",
    "submit",
    "reset",
    "button"
  ])
  const resolveAutoDir = (node: SvgDomNode, isRoot = true): "ltr" | "rtl" | undefined => {
    if (isRoot && node.ns === "http://www.w3.org/1999/xhtml" && node.tag === "input") {
      const iType = getHtmlInputType(node)
      if (!autoDirInputTypes.has(iType)) return undefined
      const val = sanitizeHtmlInputValue(node, iType)
      return val !== "" ? findFirstStrongDir(val) : undefined
    }
    for (const item of node.dirItems) {
      if (item === "ltr" || item === "rtl") return item
      if (item.ns === "http://www.w3.org/1999/xhtml") {
        if (
          item.tag === "bdi" || item.tag === "script" || item.tag === "style" || item.tag === "textarea" ||
          item.tag === "input"
        ) {
          continue
        }
        const cd = item.attrs.get("dir")
        if (cd !== undefined) {
          const cdl = asciiLower(cd)
          if (cdl === "ltr" || cdl === "rtl" || cdl === "auto") continue
        }
      }
      const d = resolveAutoDir(item, false)
      if (d !== undefined) return d
    }
    return undefined
  }
  const getNodeDir = (node: SvgDomNode): "ltr" | "rtl" => {
    if (
      node.ns === "http://www.w3.org/1999/xhtml" && node.tag === "input" &&
      asciiLower(node.attrs.get("type") ?? "text") === "tel"
    ) {
      const ownDir = node.attrs.get("dir")
      const ownDl = ownDir !== undefined ? asciiLower(ownDir) : ""
      if (ownDl !== "ltr" && ownDl !== "rtl" && ownDl !== "auto") return "ltr"
    }
    let cur: SvgDomNode | undefined = node
    while (cur !== undefined) {
      if (cur.ns === "http://www.w3.org/1999/xhtml") {
        const d = cur.attrs.get("dir")
        if (d !== undefined) {
          const dl = asciiLower(d)
          if (dl === "rtl") return "rtl"
          if (dl === "ltr") return "ltr"
          if (dl === "auto") return resolveAutoDir(cur, true) ?? "ltr"
        }
        if (cur.tag === "bdi") return resolveAutoDir(cur, true) ?? "ltr"
      }
      cur = cur.parent
    }
    return "ltr"
  }
  const staticFalseAlwaysPseudoClasses: ReadonlySet<string> = new Set([
    "hover",
    "active",
    "focus",
    "focus-visible",
    "focus-within",
    "local-link",
    "target",
    "target-within",
    "autofill",
    "user-valid",
    "user-invalid",
    "fullscreen",
    "modal",
    "picture-in-picture",
    "popover-open",
    "playing",
    "paused",
    "seeking",
    "buffering",
    "stalled",
    "muted",
    "volume-locked"
  ])
  const staticFalseSvgOnlyPseudoClasses: ReadonlySet<string> = new Set([
    "enabled",
    "disabled",
    "checked",
    "indeterminate",
    "default",
    "valid",
    "invalid",
    "in-range",
    "out-of-range",
    "required",
    "optional",
    "read-write",
    "placeholder-shown"
  ])
  const staticTrueSvgPseudoClasses: ReadonlySet<string> = new Set(["defined", "read-only"])
  const knownHtmlInputTypes: ReadonlySet<string> = new Set([
    "hidden",
    "text",
    "search",
    "tel",
    "url",
    "email",
    "password",
    "date",
    "month",
    "week",
    "time",
    "datetime-local",
    "number",
    "range",
    "color",
    "checkbox",
    "radio",
    "file",
    "submit",
    "image",
    "reset",
    "button"
  ])
  const parseDecimalSci = (raw: string): { readonly mantissa: bigint; readonly exp: number } | undefined => {
    const m = /^(-?)(?:(\d+)(?:\.(\d+))?|\.(\d+))(?:[eE]([+-]?\d+))?$/.exec(raw)
    if (m === null) return undefined
    const neg = m[1] === "-"
    const intPart = m[2] ?? ""
    const fracPart = m[3] ?? m[4] ?? ""
    const expPart = m[5] !== undefined ? Number.parseInt(m[5], 10) : 0
    if (!Number.isSafeInteger(expPart)) return undefined
    let digits = `${intPart}${fracPart}`
    let exp = expPart - fracPart.length
    let end = digits.length
    while (end > 1 && digits[end - 1] === "0") {
      end--
      exp++
    }
    if (end < digits.length) digits = Str.slice(0, end)(digits)
    const mantissa = BigInt(digits) * (neg ? -1n : 1n)
    return { mantissa, exp: mantissa === 0n ? 0 : exp }
  }
  const isExactDecimalStepMatch = (valStr: string, baseStr: string, stepStr: string): boolean => {
    const vd = parseDecimalSci(valStr)
    const bd = parseDecimalSci(baseStr)
    const sd = parseDecimalSci(stepStr)
    if (vd === undefined || bd === undefined || sd === undefined || sd.mantissa <= 0n) return true
    const vExp = vd.mantissa === 0n ? (bd.mantissa === 0n ? sd.exp : bd.exp) : vd.exp
    const bExp = bd.mantissa === 0n ? vExp : bd.exp
    const minExp = Math.min(vExp, bExp, sd.exp)
    const maxExp = Math.max(vExp, bExp, sd.exp)
    if (maxExp - minExp > 700) {
      const rem = (Number(valStr) - Number(baseStr)) / Number(stepStr)
      return !Number.isFinite(rem) || Math.abs(rem - Math.round(rem)) <= 1e-9
    }
    const vA = vd.mantissa * 10n ** BigInt(vExp - minExp)
    const bA = bd.mantissa * 10n ** BigInt(bExp - minExp)
    const sA = sd.mantissa * 10n ** BigInt(sd.exp - minExp)
    return (vA - bA) % sA === 0n
  }
  const hasNonWsTextInSubtree = (el: SvgDomNode, skipScript = false): boolean => {
    if (el.hasNonWsText) return true
    for (const ch of el.children) {
      if (
        skipScript && ch.tag === "script" &&
        (ch.ns === "http://www.w3.org/1999/xhtml" || ch.ns === "http://www.w3.org/2000/svg")
      ) {
        continue
      }
      if (hasNonWsTextInSubtree(ch, skipScript)) return true
    }
    return false
  }
  const htmlFloatRe = /^-?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/
  const htmlEmailRe =
    /^[a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?(?:\.[a-zA-Z0-9](?:[a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?)*$/
  const daysFromCivil = (y: number, m: number, d: number): number => {
    const yr = m <= 2 ? y - 1 : y
    const era = Math.floor(yr / 400)
    const yoe = yr - era * 400
    const doy = Math.floor((153 * (m + (m > 2 ? -3 : 9)) + 2) / 5) + d - 1
    const doe = yoe * 365 + Math.floor(yoe / 4) - Math.floor(yoe / 100) + doy
    return era * 146097 + doe - 719468
  }
  const parseTemporalVal = (type: string, raw: string): number | undefined => {
    if (type === "date") {
      const m = /^(\d{4,})-(\d{2})-(\d{2})$/.exec(raw)
      if (m === null) return undefined
      const y = Number(m[1])
      const mo = Number(m[2])
      const d = Number(m[3])
      if (y < 1 || !Num.between(mo, { minimum: 1, maximum: 12 })) return undefined
      const isLeap = (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0
      const dim = mo === 2 ? (isLeap ? 29 : 28) : (mo === 4 || mo === 6 || mo === 9 || mo === 11 ? 30 : 31)
      if (!Num.between(d, { minimum: 1, maximum: dim })) return undefined
      return daysFromCivil(y, mo, d) * 86400000
    }
    if (type === "month") {
      const m = /^(\d{4,})-(\d{2})$/.exec(raw)
      if (m === null) return undefined
      const y = Number(m[1])
      const mo = Number(m[2])
      if (y < 1 || !Num.between(mo, { minimum: 1, maximum: 12 })) return undefined
      return (y - 1970) * 12 + (mo - 1)
    }
    if (type === "time") {
      const m = /^(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?$/.exec(raw)
      if (m === null) return undefined
      const h = Number(m[1])
      const mi = Number(m[2])
      const s = m[3] !== undefined ? Number(m[3]) : 0
      const ms = m[4] !== undefined ? Number(Str.padEnd(3, "0")(m[4])) : 0
      if (h > 23 || mi > 59 || s > 59) return undefined
      return ((h * 60 + mi) * 60 + s) * 1000 + ms
    }
    if (type === "datetime-local") {
      const m = /^(\d{4,}-\d{2}-\d{2})[T ](\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?)$/.exec(raw)
      if (m === null) return undefined
      const dMs = parseTemporalVal("date", m[1]!)
      const tMs = parseTemporalVal("time", m[2]!)
      return dMs !== undefined && tMs !== undefined ? dMs + tMs : undefined
    }
    if (type === "week") {
      const m = /^(\d{4,})-W(\d{2})$/.exec(raw)
      if (m === null) return undefined
      const y = Number(m[1])
      const w = Number(m[2])
      if (y < 1) return undefined
      const jan1Days = daysFromCivil(y, 1, 1)
      const jan1Dow = ((jan1Days + 4) % 7 + 7) % 7 // 0=Sun..6=Sat
      const isLeap = (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0
      const maxWeek = jan1Dow === 4 || (isLeap && jan1Dow === 3) ? 53 : 52
      if (!Num.between(w, { minimum: 1, maximum: maxWeek })) return undefined
      const jan4Days = jan1Days + 3
      const jan4IsoDow = ((jan4Days + 3) % 7 + 7) % 7 // 0=Mon..6=Sun
      const week1MonDays = jan4Days - jan4IsoDow
      return (week1MonDays + (w - 1) * 7) * 86400000
    }
    return undefined
  }
  const getHtmlInputType = (el: SvgDomNode): string => {
    const raw = asciiLower(el.attrs.get("type") ?? "text")
    return knownHtmlInputTypes.has(raw) ? raw : "text"
  }
  const sanitizeHtmlInputValue = (el: SvgDomNode, iType: string): string => {
    const raw = el.attrs.get("value") ?? ""
    if (iType === "file") return ""
    if (iType === "color") return /^#[0-9a-fA-F]{6}$/.test(raw) ? raw : "#000000"
    if (iType === "range") return htmlFloatRe.test(raw) && Number.isFinite(Number(raw)) ? raw : "50"
    if (iType === "number") return htmlFloatRe.test(raw) && Number.isFinite(Number(raw)) ? raw : ""
    if (iType === "email" || iType === "url") return trimCssSep(Str.replace(/[\r\n]/g, "")(raw))
    if (iType === "text" || iType === "search" || iType === "tel" || iType === "password") {
      return Str.replace(/[\r\n]/g, "")(raw)
    }
    if (iType === "date" || iType === "month" || iType === "week" || iType === "time" || iType === "datetime-local") {
      return parseTemporalVal(iType, raw) !== undefined ? raw : ""
    }
    return raw
  }
  const parseHtmlNonNegInt = (s: string | undefined): number | undefined => {
    if (s === undefined) return undefined
    const m = /^[ \t\n\f\r]*\+?(\d+)/.exec(s)
    return m !== null ? Number.parseInt(m[1]!, 10) : undefined
  }
  const evalXhtmlFormPseudo = (node: SvgDomNode, pName: string): "match" | "nomatch" | "unknown" => {
    const xhtml = "http://www.w3.org/1999/xhtml"
    const getInputType = getHtmlInputType
    const sanitizeInputValue = sanitizeHtmlInputValue
    const collectSubtree = (root: SvgDomNode, out: Array<SvgDomNode>): void => {
      for (const ch of root.children) {
        out.push(ch)
        collectSubtree(ch, out)
      }
    }
    const findAncestorTag = (el: SvgDomNode, targetTag: string): SvgDomNode | undefined => {
      let anc = el.parent
      while (anc !== undefined) {
        if (anc.ns === xhtml && anc.tag === targetTag) return anc
        anc = anc.parent
      }
      return undefined
    }
    const getFormOwner = (el: SvgDomNode): SvgDomNode | undefined => {
      const formAttr = el.attrs.get("form")
      if (formAttr !== undefined) {
        if (formAttr === "") return undefined
        for (const cand of svgDomNodes) {
          if (cand.ns === xhtml && cand.tag === "form" && cand.id === formAttr) return cand
        }
        return undefined
      }
      return findAncestorTag(el, "form")
    }
    const isOptionItselfDisabled = (el: SvgDomNode): boolean => {
      if (el.attrs.has("disabled")) return true
      return el.parent !== undefined && el.parent.ns === xhtml && el.parent.tag === "optgroup" &&
        el.parent.attrs.has("disabled")
    }
    const isNodeDisabled = (el: SvgDomNode): boolean => {
      const t = el.tag
      const dis = t === "input" || t === "button" || t === "select" || t === "textarea" ||
        t === "optgroup" || t === "option" || t === "fieldset"
      if (!dis) return false
      if (t === "option") return isOptionItselfDisabled(el)
      if (el.attrs.has("disabled")) return true
      let anc = el.parent
      let prev: SvgDomNode = el
      while (anc !== undefined) {
        if (anc.ns === xhtml && anc.tag === "fieldset" && anc.attrs.has("disabled")) {
          let firstLegend: SvgDomNode | undefined
          for (const ch of anc.children) {
            if (ch.ns === xhtml && ch.tag === "legend") {
              firstLegend = ch
              break
            }
          }
          if (firstLegend !== prev) return true
        }
        prev = anc
        anc = anc.parent
      }
      return false
    }
    const getRadioGroup = (el: SvgDomNode): ReadonlyArray<SvgDomNode> => {
      const rName = el.attrs.get("name") ?? ""
      if (rName === "") return [el]
      const formOwner = getFormOwner(el)
      const out: Array<SvgDomNode> = []
      for (const cand of svgDomNodes) {
        if (
          cand.ns === xhtml && cand.tag === "input" && getInputType(cand) === "radio" &&
          (cand.attrs.get("name") ?? "") === rName && getFormOwner(cand) === formOwner
        ) {
          out.push(cand)
        }
      }
      return out
    }
    const isRadioChecked = (el: SvgDomNode): boolean => {
      if (!el.attrs.has("checked")) return false
      const group = getRadioGroup(el)
      let lastChecked: SvgDomNode | undefined
      for (const cand of group) {
        if (cand.attrs.has("checked")) lastChecked = cand
      }
      return lastChecked === el
    }
    const getSelectedOption = (sel: SvgDomNode): SvgDomNode | undefined => {
      const sizeNum = parseHtmlNonNegInt(sel.attrs.get("size")) ?? 1
      const displaySize = sizeNum > 0 ? sizeNum : 1
      const all: Array<SvgDomNode> = []
      collectSubtree(sel, all)
      let lastSelected: SvgDomNode | undefined
      let firstEnabled: SvgDomNode | undefined
      for (const cand of all) {
        if (cand.ns === xhtml && cand.tag === "option" && findAncestorTag(cand, "select") === sel) {
          if (cand.attrs.has("selected")) lastSelected = cand
          if (firstEnabled === undefined && !isOptionItselfDisabled(cand)) firstEnabled = cand
        }
      }
      if (lastSelected !== undefined) return lastSelected
      return displaySize <= 1 ? firstEnabled : undefined
    }
    const isOptionChecked = (el: SvgDomNode): boolean => {
      const sel = findAncestorTag(el, "select")
      if (sel === undefined) return el.attrs.has("selected")
      if (sel.attrs.has("multiple")) return el.attrs.has("selected")
      return getSelectedOption(sel) === el
    }
    const isCheckedEl = (el: SvgDomNode): boolean => {
      if (el.tag === "input") {
        const it = getInputType(el)
        if (it === "checkbox") return el.attrs.has("checked")
        if (it === "radio") return isRadioChecked(el)
        return false
      }
      if (el.tag === "option") return isOptionChecked(el)
      return false
    }
    const isSubmitButton = (el: SvgDomNode): boolean => {
      if (el.tag === "button") {
        const hasType = el.attrs.has("type")
        const bt = hasType ? asciiLower(el.attrs.get("type")!) : ""
        if (bt === "submit") return true
        if (bt === "button" || bt === "reset") return false
        if (el.attrs.has("commandfor") || el.attrs.has("command")) return false
        if (el.parent !== undefined && el.parent.ns === xhtml && el.parent.tag === "select") return false
        return true
      }
      if (el.tag === "input") {
        const it = getInputType(el)
        return it === "submit" || it === "image"
      }
      return false
    }
    const isControlValidState = (el: SvgDomNode): "valid" | "invalid" | "none" => {
      const t = el.tag
      if (t === "form") {
        for (const cand of svgDomNodes) {
          if (cand.ns !== xhtml || cand === el) continue
          const ct = cand.tag
          if (ct !== "input" && ct !== "select" && ct !== "textarea" && ct !== "button") continue
          if (getFormOwner(cand) === el && isControlValidState(cand) === "invalid") return "invalid"
        }
        return "valid"
      }
      if (t === "fieldset") {
        const all: Array<SvgDomNode> = []
        collectSubtree(el, all)
        for (const cand of all) {
          if (cand.ns !== xhtml) continue
          const ct = cand.tag
          if (ct !== "input" && ct !== "select" && ct !== "textarea" && ct !== "button") continue
          if (isControlValidState(cand) === "invalid") return "invalid"
        }
        return "valid"
      }
      if (t === "button") {
        if (isNodeDisabled(el) || findAncestorTag(el, "datalist") !== undefined) return "none"
        return isSubmitButton(el) ? "valid" : "none"
      }
      if (t !== "input" && t !== "textarea" && t !== "select") return "none"
      if (isNodeDisabled(el) || findAncestorTag(el, "datalist") !== undefined) return "none"
      if (t === "textarea") {
        if (el.attrs.has("readonly")) return "none"
        return el.attrs.has("required") && !el.hasText ? "invalid" : "valid"
      }
      if (t === "select") {
        if (!el.attrs.has("required")) return "valid"
        if (el.attrs.has("multiple")) {
          const all: Array<SvgDomNode> = []
          collectSubtree(el, all)
          for (const cand of all) {
            if (
              cand.ns === xhtml && cand.tag === "option" && findAncestorTag(cand, "select") === el &&
              cand.attrs.has("selected")
            ) {
              return "valid"
            }
          }
          return "invalid"
        }
        const selectedOpt = getSelectedOption(el)
        if (selectedOpt === undefined) return "invalid"
        const sizeNum = parseHtmlNonNegInt(el.attrs.get("size")) ?? 1
        const displaySize = sizeNum > 0 ? sizeNum : 1
        const allOpts: Array<SvgDomNode> = []
        collectSubtree(el, allOpts)
        let firstOpt: SvgDomNode | undefined
        for (const cand of allOpts) {
          if (cand.ns === xhtml && cand.tag === "option" && findAncestorTag(cand, "select") === el) {
            firstOpt = cand
            break
          }
        }
        const isPlaceholderOpt = firstOpt === selectedOpt && firstOpt.parent === el
        if (displaySize <= 1 && isPlaceholderOpt) {
          const optVal = selectedOpt.attrs.has("value")
            ? (selectedOpt.attrs.get("value") ?? "")
            : (hasNonWsTextInSubtree(selectedOpt, true) ? "x" : "")
          if (optVal === "") return "invalid"
        }
        return "valid"
      }
      // input
      const it = getInputType(el)
      if (it === "hidden" || it === "button" || it === "reset") return "none"
      if (
        el.attrs.has("readonly") &&
        (it === "text" || it === "search" || it === "url" || it === "tel" || it === "email" ||
          it === "password" || it === "date" || it === "month" || it === "week" || it === "time" ||
          it === "datetime-local" || it === "number")
      ) {
        return "none"
      }
      if (it === "range" || it === "color" || it === "submit" || it === "image") return "valid"
      if (it === "radio") {
        const group = getRadioGroup(el)
        let anyReq = false
        let anyChk = false
        for (const cand of group) {
          if (cand.attrs.has("required")) anyReq = true
          if (cand.attrs.has("checked")) anyChk = true
        }
        return anyReq && !anyChk ? "invalid" : "valid"
      }
      if (it === "checkbox") {
        return el.attrs.has("required") && !el.attrs.has("checked") ? "invalid" : "valid"
      }
      if (it === "file") {
        return el.attrs.has("required") ? "invalid" : "valid"
      }
      const val = sanitizeInputValue(el, it)
      if (el.attrs.has("required") && val === "") return "invalid"
      if (val === "") return "valid"
      if (it === "email") {
        const parts = el.attrs.has("multiple") ? Str.split(",")(val) : [val]
        for (const p of parts) {
          if (!htmlEmailRe.test(trimCssSep(p))) return "invalid"
        }
      } else if (it === "url") {
        if (!URL.canParse(val)) return "invalid"
      } else if (it === "number") {
        const v = Number(val)
        const minAttr = el.attrs.get("min")
        const maxAttr = el.attrs.get("max")
        const minStr = minAttr !== undefined && htmlFloatRe.test(minAttr) && Number.isFinite(Number(minAttr))
          ? minAttr
          : undefined
        const maxStr = maxAttr !== undefined && htmlFloatRe.test(maxAttr) && Number.isFinite(Number(maxAttr))
          ? maxAttr
          : undefined
        const minV = minStr !== undefined ? Number(minStr) : undefined
        const maxV = maxStr !== undefined ? Number(maxStr) : undefined
        if ((minV !== undefined && v < minV) || (maxV !== undefined && v > maxV)) return "invalid"
        const stepAttr = el.attrs.get("step")
        const stepLower = stepAttr !== undefined ? asciiLower(stepAttr) : undefined
        if (stepLower !== "any") {
          const stepStr = stepLower !== undefined && htmlFloatRe.test(stepLower) && Number(stepLower) > 0 &&
              Number.isFinite(Number(stepLower))
            ? stepLower
            : "1"
          const baseStr = minStr ?? val
          if (!isExactDecimalStepMatch(val, baseStr, stepStr)) return "invalid"
        }
      } else if (it === "date" || it === "month" || it === "week" || it === "time" || it === "datetime-local") {
        const v = parseTemporalVal(it, val)
        if (v !== undefined) {
          const minAttr = el.attrs.get("min")
          const maxAttr = el.attrs.get("max")
          const minV = minAttr !== undefined ? parseTemporalVal(it, minAttr) : undefined
          const maxV = maxAttr !== undefined ? parseTemporalVal(it, maxAttr) : undefined
          const oor = it === "time" && minV !== undefined && maxV !== undefined && minV > maxV
            ? (v < minV && v > maxV)
            : (minV !== undefined && v < minV) || (maxV !== undefined && v > maxV)
          if (oor) return "invalid"
          const stepAttr = el.attrs.get("step")
          const stepLower = stepAttr !== undefined ? asciiLower(stepAttr) : undefined
          if (stepLower !== "any") {
            const scale = it === "date"
              ? 86400000
              : it === "week"
              ? 604800000
              : it === "month"
              ? 1
              : 1000
            const defStep = it === "time" || it === "datetime-local" ? 60 : 1
            const rawStep = stepLower !== undefined && htmlFloatRe.test(stepLower) && Number(stepLower) > 0 &&
                Number.isFinite(Number(stepLower))
              ? Number(stepLower)
              : defStep
            const allowedStep = (it === "date" || it === "month" || it === "week")
              ? Math.max(1, Math.round(rawStep)) * scale
              : rawStep * scale
            const stepBase = minV ?? v
            const rem = (v - stepBase) / allowedStep
            if (Math.abs(rem - Math.round(rem)) > 1e-9) return "invalid"
          }
        }
      }
      if (
        (it === "text" || it === "search" || it === "url" || it === "tel" || it === "email" || it === "password") &&
        el.attrs.has("pattern")
      ) {
        const pat = el.attrs.get("pattern")!
        try {
          const re = new RegExp(`^(?:${pat})$`, "v")
          if (it === "email" && el.attrs.has("multiple")) {
            for (const p of Str.split(",")(val)) {
              if (!re.test(trimCssSep(p))) return "invalid"
            }
          } else if (!re.test(val)) {
            return "invalid"
          }
        } catch {
          // Invalid v-mode pattern regex is ignored per HTML spec
        }
      }
      return "valid"
    }
    const tag = node.tag
    const isInput = tag === "input"
    const inputType = isInput ? getInputType(node) : ""
    const isCheckable = isInput && (inputType === "checkbox" || inputType === "radio")
    const isDisableable = isInput || tag === "button" || tag === "select" || tag === "textarea" ||
      tag === "optgroup" || tag === "option" || tag === "fieldset"
    if (pName === "checked") return isCheckedEl(node) ? "match" : "nomatch"
    if (pName === "disabled") return isNodeDisabled(node) ? "match" : "nomatch"
    if (pName === "enabled") return isDisableable && !isNodeDisabled(node) ? "match" : "nomatch"
    if (pName === "indeterminate") {
      if (tag === "progress") return node.attrs.has("value") ? "nomatch" : "match"
      if (isInput && inputType === "radio") {
        const group = getRadioGroup(node)
        for (const cand of group) {
          if (cand.attrs.has("checked")) return "nomatch"
        }
        return "match"
      }
      return "nomatch"
    }
    if (pName === "required" || pName === "optional") {
      if (
        (isInput && inputType !== "hidden" && inputType !== "range" && inputType !== "color" &&
          inputType !== "button" && inputType !== "submit" && inputType !== "reset" && inputType !== "image") ||
        tag === "select" || tag === "textarea"
      ) {
        const req = node.attrs.has("required")
        return (pName === "required" ? req : !req) ? "match" : "nomatch"
      }
      return "nomatch"
    }
    if (pName === "read-write" || pName === "read-only") {
      let isCe = false
      let anc: SvgDomNode | undefined = node
      while (anc !== undefined) {
        if (anc.ns === xhtml) {
          const ce = anc.attrs.get("contenteditable")
          if (ce !== undefined) {
            const cel = asciiLower(ce)
            if (cel === "" || cel === "true" || cel === "plaintext-only") {
              isCe = true
              break
            }
            if (cel === "false") {
              isCe = false
              break
            }
          }
        }
        anc = anc.parent
      }
      const isEditableControl =
        ((isInput && inputType !== "hidden" && inputType !== "checkbox" && inputType !== "radio" &&
          inputType !== "button" && inputType !== "submit" && inputType !== "reset" && inputType !== "image" &&
          inputType !== "range" && inputType !== "color" && inputType !== "file") || tag === "textarea") &&
        !node.attrs.has("readonly") && !isNodeDisabled(node)
      const rw = isInput || tag === "textarea" ? isEditableControl : isCe
      return (pName === "read-write" ? rw : !rw) ? "match" : "nomatch"
    }
    if (pName === "defined") {
      return Str.includes("-")(tag) ? "unknown" : "match"
    }
    if (pName === "placeholder-shown") {
      const supportsPlaceholder = tag === "textarea" || (
        isInput && (
          inputType === "text" || inputType === "search" || inputType === "url" || inputType === "tel" ||
          inputType === "email" || inputType === "password" || inputType === "number"
        )
      )
      if (supportsPlaceholder && node.attrs.has("placeholder")) {
        const hasVal = isInput ? sanitizeInputValue(node, inputType) !== "" : node.hasText
        return hasVal ? "nomatch" : "match"
      }
      return "nomatch"
    }
    if (pName === "default") {
      if (isCheckable) return node.attrs.has("checked") ? "match" : "nomatch"
      if (tag === "option") return node.attrs.has("selected") ? "match" : "nomatch"
      if (isSubmitButton(node)) {
        const formOwner = getFormOwner(node)
        if (formOwner === undefined) return "nomatch"
        for (const cand of svgDomNodes) {
          if (cand.ns !== xhtml) continue
          if (isSubmitButton(cand) && getFormOwner(cand) === formOwner) {
            return cand === node ? "match" : "nomatch"
          }
        }
      }
      return "nomatch"
    }
    if (pName === "in-range" || pName === "out-of-range") {
      if (isInput && !isNodeDisabled(node) && !node.attrs.has("readonly")) {
        if (inputType === "range") return pName === "in-range" ? "match" : "nomatch"
        if (inputType === "number") {
          const minAttr = node.attrs.get("min")
          const maxAttr = node.attrs.get("max")
          const minV = minAttr !== undefined && htmlFloatRe.test(minAttr) && Number.isFinite(Number(minAttr))
            ? Number(minAttr)
            : undefined
          const maxV = maxAttr !== undefined && htmlFloatRe.test(maxAttr) && Number.isFinite(Number(maxAttr))
            ? Number(maxAttr)
            : undefined
          if (minV === undefined && maxV === undefined) return "nomatch"
          const val = sanitizeInputValue(node, inputType)
          if (val === "") return pName === "in-range" ? "match" : "nomatch"
          const v = Number(val)
          const oor = (minV !== undefined && v < minV) || (maxV !== undefined && v > maxV)
          return (pName === "out-of-range" ? oor : !oor) ? "match" : "nomatch"
        }
        if (
          inputType === "date" || inputType === "month" || inputType === "week" ||
          inputType === "time" || inputType === "datetime-local"
        ) {
          const minAttr = node.attrs.get("min")
          const maxAttr = node.attrs.get("max")
          const minV = minAttr !== undefined ? parseTemporalVal(inputType, minAttr) : undefined
          const maxV = maxAttr !== undefined ? parseTemporalVal(inputType, maxAttr) : undefined
          if (minV === undefined && maxV === undefined) return "nomatch"
          const val = sanitizeInputValue(node, inputType)
          if (val === "") return pName === "in-range" ? "match" : "nomatch"
          const v = parseTemporalVal(inputType, val)
          if (v === undefined) return pName === "in-range" ? "match" : "nomatch"
          const oor = inputType === "time" && minV !== undefined && maxV !== undefined && minV > maxV
            ? (v < minV && v > maxV)
            : (minV !== undefined && v < minV) || (maxV !== undefined && v > maxV)
          return (pName === "out-of-range" ? oor : !oor) ? "match" : "nomatch"
        }
      }
      return "nomatch"
    }
    if (pName === "valid" || pName === "invalid") {
      const st = isControlValidState(node)
      if (st === "none") return "nomatch"
      return st === pName ? "match" : "nomatch"
    }
    return isDisableable ? "unknown" : "nomatch"
  }
  const getSiblings = (
    node: SvgDomNode
  ): { readonly siblings: ReadonlyArray<SvgDomNode>; readonly truncated: boolean } =>
    node.parent !== undefined
      ? { siblings: node.parent.children, truncated: node.parent.childrenTruncated }
      : { siblings: [node], truncated: false }
  const indexInSiblings = (node: SvgDomNode, siblings: ReadonlyArray<SvgDomNode>): number => {
    for (let k = 0; k < siblings.length; k++) {
      if (siblings[k] === node) return k
    }
    return -1
  }
  const indexInParent = (node: SvgDomNode): number => {
    const siblings = node.parent?.children
    if (siblings === undefined) return -1
    return indexInSiblings(node, siblings)
  }
  const evalCompoundOnNode = (
    node: SvgDomNode,
    compound: string,
    defaultCssNs: string | undefined,
    cssNsPrefixes: ReadonlyMap<string, string>,
    depth = 0,
    enforceDefaultNs = false
  ): "match" | "nomatch" | "unknown" => {
    if (depth > 16) return "unknown"
    const n = compound.length
    let i = 0
    const skipComm = (k: number): number => {
      let c = k
      while (c + 1 < n && compound[c] === "/" && compound[c + 1] === "*") {
        const end = findAfter(compound, "*/", c + 2)
        if (end < 0) return n
        c = end + 2
      }
      return c
    }
    let hasExplicitNs = false
    let matchedAny = false
    let hasUnknown = false
    while (i < n) {
      i = skipComm(i)
      if (i >= n) break
      const ch = compound[i]!
      if (ch === "*") {
        const afterStar = skipComm(i + 1)
        if (afterStar < n && compound[afterStar] === "|") {
          hasExplicitNs = true
          i = skipComm(afterStar + 1)
          if (i < n && compound[i] === "*") {
            i++
            matchedAny = true
          } else {
            const t = readCssIdent(compound, i)
            if (t === undefined || t.ident !== node.tag) return "nomatch"
            i = t.end
            matchedAny = true
          }
          continue
        }
        if (defaultCssNs !== undefined && node.ns !== defaultCssNs) return "nomatch"
        i++
        matchedAny = true
      } else if (ch === "|") {
        hasExplicitNs = true
        if (node.ns !== "") return "nomatch"
        i = skipComm(i + 1)
        if (i < n && compound[i] === "*") {
          i++
          matchedAny = true
        } else {
          const t = readCssIdent(compound, i)
          if (t === undefined || t.ident !== node.tag) return "nomatch"
          i = t.end
          matchedAny = true
        }
      } else if (ch === "#") {
        const id = readCssIdent(compound, i + 1)
        if (id === undefined || node.id !== id.ident) return "nomatch"
        i = id.end
        matchedAny = true
      } else if (ch === ".") {
        const c = readCssIdent(compound, skipComm(i + 1))
        if (c === undefined || !node.classes.has(c.ident)) return "nomatch"
        i = c.end
        matchedAny = true
      } else if (ch === "[") {
        const pa = parseAttrSelector(compound, i, cssNsPrefixes)
        if (pa === undefined || !matchAttrSelectorOn(node.attrs, pa, node.nsPrefixes)) return "nomatch"
        i = pa.end
        matchedAny = true
      } else if (ch === ":") {
        let pStart = skipComm(i + 1)
        if (pStart < n && compound[pStart] === ":") return "nomatch"
        const p = readCssIdent(compound, pStart)
        if (p === undefined) return "nomatch"
        const pName = Str.toLowerCase(p.ident)
        const isFunc = p.end < n && compound[p.end] === "("
        if (isFunc) {
          const paren = readBalancedParens(compound, p.end)
          if (paren === undefined) return "nomatch"
          if (pName === "not") {
            let subUnknown = false
            for (const arg of splitCssSelectors(paren.inner)) {
              const r = evalComplexOnNode(node, arg, defaultCssNs, cssNsPrefixes, depth + 1)
              if (r === "match") return "nomatch"
              if (r === "unknown") subUnknown = true
            }
            if (subUnknown) hasUnknown = true
          } else if (pName === "is" || pName === "where") {
            let subMatch = false
            let subUnknown = false
            for (const arg of splitCssSelectors(paren.inner)) {
              if (validateAndMeasureCssSelector(arg, cssNsPrefixes, 1, false, true, true) === undefined) continue
              const r = evalComplexOnNode(node, arg, defaultCssNs, cssNsPrefixes, depth + 1)
              if (r === "match") {
                subMatch = true
                break
              }
              if (r === "unknown") subUnknown = true
            }
            if (!subMatch) {
              if (subUnknown) hasUnknown = true
              else return "nomatch"
            }
          } else if (pName === "nth-child" || pName === "nth-last-child") {
            const { siblings, truncated } = getSiblings(node)
            const { anb, ofSel } = splitNthOf(paren.inner)
            const ab = parseAnPlusB(anb)
            if (ab === undefined) return "nomatch"
            if (pName === "nth-last-child" && truncated) {
              hasUnknown = true
            } else {
              const myIdx = indexInSiblings(node, siblings)
              if (myIdx < 0) return "nomatch"
              if (ofSel === undefined) {
                const oneBased = pName === "nth-child" ? myIdx + 1 : siblings.length - myIdx
                if (!matchesAnPlusB(ab, oneBased)) return "nomatch"
              } else {
                const ofArgs = splitCssSelectors(ofSel)
                const matchOf = (cand: SvgDomNode): "match" | "nomatch" | "unknown" => {
                  let u = false
                  for (const a of ofArgs) {
                    const r = evalComplexOnNode(cand, a, defaultCssNs, cssNsPrefixes, depth + 1, enforceDefaultNs)
                    if (r === "match") return "match"
                    if (r === "unknown") u = true
                  }
                  return u ? "unknown" : "nomatch"
                }
                const selfOf = matchOf(node)
                if (selfOf === "nomatch") return "nomatch"
                if (selfOf === "unknown") {
                  hasUnknown = true
                } else {
                  let count = 0
                  let sibUnknown = false
                  if (pName === "nth-child") {
                    for (let k = 0; k < myIdx; k++) {
                      const r = matchOf(siblings[k]!)
                      if (r === "match") count++
                      else if (r === "unknown") sibUnknown = true
                    }
                  } else {
                    for (let k = myIdx + 1; k < siblings.length; k++) {
                      const r = matchOf(siblings[k]!)
                      if (r === "match") count++
                      else if (r === "unknown") sibUnknown = true
                    }
                  }
                  if (sibUnknown) hasUnknown = true
                  else if (!matchesAnPlusB(ab, count + 1)) return "nomatch"
                }
              }
            }
          } else if (pName === "nth-of-type" || pName === "nth-last-of-type") {
            const { siblings, truncated } = getSiblings(node)
            const ab = parseAnPlusB(paren.inner)
            if (ab === undefined) return "nomatch"
            if (pName === "nth-last-of-type" && truncated) {
              hasUnknown = true
            } else {
              const myIdx = indexInSiblings(node, siblings)
              if (myIdx < 0) return "nomatch"
              let count = 0
              if (pName === "nth-of-type") {
                for (let k = 0; k < myIdx; k++) {
                  const s = siblings[k]!
                  if (s.tag === node.tag && s.ns === node.ns) count++
                }
              } else {
                for (let k = myIdx + 1; k < siblings.length; k++) {
                  const s = siblings[k]!
                  if (s.tag === node.tag && s.ns === node.ns) count++
                }
              }
              if (!matchesAnPlusB(ab, count + 1)) return "nomatch"
            }
          } else if (pName === "lang") {
            if (!matchesLangSelector(node, paren.inner)) return "nomatch"
          } else if (pName === "dir") {
            const d = parseDirArg(paren.inner)
            if (d === undefined || d !== getNodeDir(node)) return "nomatch"
          } else {
            hasUnknown = true
          }
          i = paren.end
          matchedAny = true
        } else if (pName === "root") {
          if (node.parent !== undefined) return "nomatch"
          i = p.end
          matchedAny = true
        } else if (pName === "scope") {
          if (node !== svgDomRoot) return "nomatch"
          i = p.end
          matchedAny = true
        } else if (pName === "first-child") {
          const { siblings } = getSiblings(node)
          if (siblings[0] !== node) return "nomatch"
          i = p.end
          matchedAny = true
        } else if (pName === "last-child") {
          const { siblings, truncated } = getSiblings(node)
          if (truncated) hasUnknown = true
          else if (siblings[siblings.length - 1] !== node) return "nomatch"
          i = p.end
          matchedAny = true
        } else if (pName === "only-child") {
          const { siblings, truncated } = getSiblings(node)
          if (siblings.length > 1) return "nomatch"
          if (truncated) hasUnknown = true
          else if (siblings[0] !== node) return "nomatch"
          i = p.end
          matchedAny = true
        } else if (pName === "first-of-type") {
          const { siblings } = getSiblings(node)
          const myIdx = indexInSiblings(node, siblings)
          if (myIdx < 0) return "nomatch"
          for (let k = 0; k < myIdx; k++) {
            const s = siblings[k]!
            if (s.tag === node.tag && s.ns === node.ns) return "nomatch"
          }
          i = p.end
          matchedAny = true
        } else if (pName === "last-of-type") {
          const { siblings, truncated } = getSiblings(node)
          const myIdx = indexInSiblings(node, siblings)
          if (myIdx < 0) return "nomatch"
          for (let k = myIdx + 1; k < siblings.length; k++) {
            const s = siblings[k]!
            if (s.tag === node.tag && s.ns === node.ns) return "nomatch"
          }
          if (truncated) hasUnknown = true
          i = p.end
          matchedAny = true
        } else if (pName === "only-of-type") {
          const { siblings, truncated } = getSiblings(node)
          for (const s of siblings) {
            if (s !== node && s.tag === node.tag && s.ns === node.ns) return "nomatch"
          }
          if (truncated) hasUnknown = true
          i = p.end
          matchedAny = true
        } else if (pName === "empty") {
          if (node.children.length > 0 || node.hasText) return "nomatch"
          if (node.childrenTruncated) hasUnknown = true
          i = p.end
          matchedAny = true
        } else if (pName === "any-link" || pName === "link") {
          if (!isSvgLink(node)) return "nomatch"
          i = p.end
          matchedAny = true
        } else if (pName === "visited" || staticFalseAlwaysPseudoClasses.has(pName)) {
          return "nomatch"
        } else if (staticFalseSvgOnlyPseudoClasses.has(pName) || staticTrueSvgPseudoClasses.has(pName)) {
          if (node.ns === "http://www.w3.org/1999/xhtml") {
            const r = evalXhtmlFormPseudo(node, pName)
            if (r === "nomatch") return "nomatch"
            if (r === "unknown") hasUnknown = true
          } else if (staticFalseSvgOnlyPseudoClasses.has(pName)) {
            return "nomatch"
          }
          i = p.end
          matchedAny = true
        } else {
          hasUnknown = true
          i = p.end
          matchedAny = true
        }
      } else {
        const t = readCssIdent(compound, i)
        if (t === undefined) return "nomatch"
        const afterIdent = skipComm(t.end)
        if (afterIdent < n && compound[afterIdent] === "|") {
          if (!cssNsPrefixes.has(t.ident) || cssNsPrefixes.get(t.ident) !== node.ns) return "nomatch"
          hasExplicitNs = true
          i = skipComm(afterIdent + 1)
          if (i < n && compound[i] === "*") {
            i++
            matchedAny = true
          } else {
            const loc = readCssIdent(compound, i)
            if (loc === undefined || loc.ident !== node.tag) return "nomatch"
            i = loc.end
            matchedAny = true
          }
        } else {
          if (t.ident !== node.tag || (defaultCssNs !== undefined && node.ns !== defaultCssNs)) return "nomatch"
          i = t.end
          matchedAny = true
        }
      }
    }
    if (!matchedAny) return "nomatch"
    if (enforceDefaultNs && !hasExplicitNs && defaultCssNs !== undefined && node.ns !== defaultCssNs) return "nomatch"
    return hasUnknown ? "unknown" : "match"
  }
  const evalComplexOnNode = (
    node: SvgDomNode,
    selRaw: string,
    defaultCssNs: string | undefined,
    cssNsPrefixes: ReadonlyMap<string, string>,
    depth = 0,
    enforceRightmostDefaultNs = false
  ): "match" | "nomatch" | "unknown" => {
    if (depth > 16) return "unknown"
    const parsed = parseComplexSelectorParts(selRaw)
    if (parsed === undefined || parsed.leadingComb !== " ") return "nomatch"
    const lastIdx = parsed.parts.length - 1
    const matchChain = (cur: SvgDomNode, idx: number): "match" | "nomatch" | "unknown" => {
      const p = parsed.parts[idx]!
      const selfRes = evalCompoundOnNode(
        cur,
        p.compound,
        defaultCssNs,
        cssNsPrefixes,
        depth + 1,
        idx < lastIdx || enforceRightmostDefaultNs
      )
      if (selfRes === "nomatch") return "nomatch"
      if (idx === 0) return selfRes
      const comb = p.comb
      let anyUnknown = false
      if (comb === ">") {
        if (cur.parent === undefined) return "nomatch"
        const r = matchChain(cur.parent, idx - 1)
        return r === "match" ? selfRes : r
      }
      if (comb === " ") {
        let anc = cur.parent
        while (anc !== undefined) {
          const r = matchChain(anc, idx - 1)
          if (r === "match") return selfRes
          if (r === "unknown") anyUnknown = true
          anc = anc.parent
        }
        return anyUnknown ? "unknown" : "nomatch"
      }
      if (comb === "+" || comb === "~") {
        const siblings = cur.parent?.children
        if (siblings === undefined) return "nomatch"
        const myIdx = indexInParent(cur)
        if (myIdx <= 0) return "nomatch"
        const startIdx = comb === "+" ? myIdx - 1 : 0
        for (let s = myIdx - 1; s >= startIdx; s--) {
          const r = matchChain(siblings[s]!, idx - 1)
          if (r === "match") return selfRes
          if (r === "unknown") anyUnknown = true
        }
        return anyUnknown ? "unknown" : "nomatch"
      }
      return "unknown"
    }
    return matchChain(node, parsed.parts.length - 1)
  }
  const parseComplexSelectorParts = (
    selRaw: string
  ): {
    readonly leadingComb: string
    readonly parts: ReadonlyArray<{ readonly comb: string; readonly compound: string }>
  } | undefined => {
    const n = selRaw.length
    let i = 0
    const skipWsComm = (): void => {
      while (i < n) {
        if (isCssWs(selRaw[i]!)) i++
        else if (selRaw[i] === "/" && i + 1 < n && selRaw[i + 1] === "*") {
          const end = findAfter(selRaw, "*/", i + 2)
          i = end < 0 ? n : end + 2
        } else break
      }
    }
    skipWsComm()
    let leadingComb = " "
    if (i < n && (selRaw[i] === ">" || selRaw[i] === "+" || selRaw[i] === "~")) {
      leadingComb = selRaw[i]!
      i++
      skipWsComm()
    }
    const parts: Array<{ readonly comb: string; readonly compound: string }> = []
    let curComb = leadingComb
    while (i < n) {
      const start = i
      let depth = 0
      while (i < n) {
        const ch = selRaw[i]!
        if (ch === "\\" && i + 1 < n) {
          i++
          let hexCount = 0
          while (i < n && hexCount < 6 && /[0-9a-fA-F]/.test(selRaw[i]!)) {
            i++
            hexCount++
          }
          if (hexCount > 0) {
            if (i < n && selRaw[i] === "\r" && i + 1 < n && selRaw[i + 1] === "\n") i += 2
            else if (i < n && isCssWs(selRaw[i]!)) i++
          } else {
            i++
          }
        } else if (ch === "/" && i + 1 < n && selRaw[i + 1] === "*") {
          const end = findAfter(selRaw, "*/", i + 2)
          i = end < 0 ? n : end + 2
        } else if (ch === "\"" || ch === "'") {
          const q = ch
          i++
          while (i < n) {
            const sc = selRaw[i]!
            i++
            if (sc === "\\" && i < n) i++
            else if (sc === q) break
          }
        } else if (ch === "(" || ch === "[") {
          depth++
          i++
        } else if (ch === ")" || ch === "]") {
          if (depth > 0) depth--
          i++
        } else if (depth === 0 && (isCssWs(ch) || ch === ">" || ch === "+" || ch === "~")) {
          break
        } else {
          i++
        }
      }
      const compound = Str.slice(start, i)(selRaw)
      if (compound === "") return undefined
      parts.push({ comb: curComb, compound })
      let nextComb = " "
      let sawWs = false
      while (i < n) {
        const ch = selRaw[i]!
        if (isCssWs(ch)) {
          sawWs = true
          i++
        } else if (ch === "/" && i + 1 < n && selRaw[i + 1] === "*") {
          const end = findAfter(selRaw, "*/", i + 2)
          i = end < 0 ? n : end + 2
        } else if (ch === ">" || ch === "+" || ch === "~") {
          nextComb = ch
          i++
          skipWsComm()
          break
        } else {
          break
        }
      }
      if (i < n && !sawWs && nextComb === " ") return undefined
      curComb = nextComb
    }
    return parts.length > 0 ? { leadingComb, parts } : undefined
  }
  const evalRelativeHasArg = (
    arg: string,
    defaultCssNs: string | undefined,
    cssNsPrefixes: ReadonlyMap<string, string>
  ): "match" | "nomatch" | "unknown" => {
    const parsed = parseComplexSelectorParts(arg)
    if (parsed === undefined) return "nomatch"
    if (parsed.leadingComb === "+" || parsed.leadingComb === "~") return "nomatch"
    const lastPartIdx = parsed.parts.length - 1
    const matchChain = (node: SvgDomNode, idx: number): "match" | "nomatch" | "unknown" => {
      const p = parsed.parts[idx]!
      const selfRes = evalCompoundOnNode(node, p.compound, defaultCssNs, cssNsPrefixes, 0, idx < lastPartIdx)
      if (selfRes === "nomatch") return "nomatch"
      if (idx === 0) {
        if (p.comb === ">") return node.parent === svgDomRoot ? selfRes : "nomatch"
        // descendant of svgDomRoot (every node in svgDomNodes is a descendant of svgDomRoot)
        return selfRes
      }
      const comb = p.comb
      let anyUnknown = false
      if (comb === ">") {
        if (node.parent === undefined || node.parent === svgDomRoot) return "nomatch"
        const r = matchChain(node.parent, idx - 1)
        if (r === "match") return selfRes
        return r
      }
      if (comb === " ") {
        let anc = node.parent
        while (anc !== undefined && anc !== svgDomRoot) {
          const r = matchChain(anc, idx - 1)
          if (r === "match") return selfRes
          if (r === "unknown") anyUnknown = true
          anc = anc.parent
        }
        return anyUnknown ? "unknown" : "nomatch"
      }
      if (comb === "+" || comb === "~") {
        const siblings = node.parent?.children
        if (siblings === undefined) return "nomatch"
        const myIdx = indexInParent(node)
        if (myIdx <= 0) return "nomatch"
        const startIdx = comb === "+" ? myIdx - 1 : 0
        for (let s = myIdx - 1; s >= startIdx; s--) {
          const r = matchChain(siblings[s]!, idx - 1)
          if (r === "match") return selfRes
          if (r === "unknown") anyUnknown = true
        }
        return anyUnknown ? "unknown" : "nomatch"
      }
      return "unknown"
    }
    let anyUnknown = false
    const lastIdx = parsed.parts.length - 1
    for (const node of svgDomNodes) {
      const r = matchChain(node, lastIdx)
      if (r === "match") return "match"
      if (r === "unknown") anyUnknown = true
    }
    return svgDomTruncated || anyUnknown ? "unknown" : "nomatch"
  }
  type RootMatchResult =
    | { readonly _tag: "match"; readonly spec: readonly [number, number, number] }
    | { readonly _tag: "nomatch" }
    | { readonly _tag: "unknown" }
  const evalRootSelector = (
    selRaw: string,
    defaultCssNs: string | undefined,
    cssNsPrefixes: ReadonlyMap<string, string>,
    nesting = 0,
    enforceDefaultNs = true
  ): RootMatchResult => {
    if (nesting > 16) return { _tag: "unknown" }
    const svgNs = "http://www.w3.org/2000/svg"
    const n = selRaw.length
    let i = 0
    const skipWsAndComments = (): void => {
      while (i < n) {
        if (isCssWs(selRaw[i]!)) {
          i++
        } else if (selRaw[i] === "/" && i + 1 < n && selRaw[i + 1] === "*") {
          const end = findAfter(selRaw, "*/", i + 2)
          if (end < 0) {
            i = n
            return
          }
          i = end + 2
        } else {
          break
        }
      }
    }
    skipWsAndComments()
    if (i >= n) return { _tag: "nomatch" }
    const skipCommentsFrom = (k: number): number => {
      let j = k
      while (j + 1 < n && selRaw[j] === "/" && selRaw[j + 1] === "*") {
        const end = findAfter(selRaw, "*/", j + 2)
        if (end < 0) return n
        j = end + 2
      }
      return j
    }
    let ids = 0
    let cls = 0
    let types = 0
    let matchedAny = false
    let hasExplicitNs = false
    let hasTypeOrUniv = false
    let hasSub = false
    let hasUnknown = false
    while (i < n) {
      const ch = selRaw[i]!
      if (isCssWs(ch)) {
        skipWsAndComments()
        if (i !== n) return { _tag: "nomatch" }
        if (!matchedAny) return { _tag: "nomatch" }
        if (enforceDefaultNs && !hasExplicitNs && defaultCssNs !== undefined && defaultCssNs !== svgNs) {
          return { _tag: "nomatch" }
        }
        return hasUnknown ? { _tag: "unknown" } : { _tag: "match", spec: [ids, cls, types] }
      }
      if (ch === "/" && i + 1 < n && selRaw[i + 1] === "*") {
        const end = findAfter(selRaw, "*/", i + 2)
        if (end < 0) return { _tag: "nomatch" }
        i = end + 2
        continue
      }
      if (ch === ">" || ch === "+" || ch === "~") return { _tag: "nomatch" }
      if (ch === "*") {
        if (hasTypeOrUniv || hasSub) return { _tag: "nomatch" }
        hasTypeOrUniv = true
        const afterStar = skipCommentsFrom(i + 1)
        if (afterStar < n && selRaw[afterStar] === "|") {
          hasExplicitNs = true
          i = skipCommentsFrom(afterStar + 1)
          if (i < n && selRaw[i] === "*") {
            i++
            matchedAny = true
          } else {
            const t = readCssIdent(selRaw, i)
            if (t === undefined || t.ident !== "svg") return { _tag: "nomatch" }
            types++
            i = t.end
            matchedAny = true
          }
          continue
        }
        if (defaultCssNs !== undefined && defaultCssNs !== svgNs) return { _tag: "nomatch" }
        i++
        matchedAny = true
      } else if (ch === "|") {
        return { _tag: "nomatch" }
      } else if (ch === "[") {
        const parsedAttr = parseAttrSelector(selRaw, i, cssNsPrefixes)
        if (parsedAttr === undefined || !matchAttrSelector(parsedAttr)) return { _tag: "nomatch" }
        cls++
        hasSub = true
        i = parsedAttr.end
        matchedAny = true
      } else if (ch === "#") {
        const id = readCssIdent(selRaw, i + 1)
        if (id === undefined || svgId === undefined || id.ident !== svgId) return { _tag: "nomatch" }
        ids++
        hasSub = true
        i = id.end
        matchedAny = true
      } else if (ch === ".") {
        const c = readCssIdent(selRaw, skipCommentsFrom(i + 1))
        if (c === undefined || !svgClasses.has(c.ident)) return { _tag: "nomatch" }
        cls++
        hasSub = true
        i = c.end
        matchedAny = true
      } else if (ch === ":") {
        let pStart = skipCommentsFrom(i + 1)
        const isDouble = pStart < n && selRaw[pStart] === ":"
        if (isDouble) pStart = skipCommentsFrom(pStart + 1)
        const p = readCssIdent(selRaw, pStart)
        if (p === undefined) return { _tag: "nomatch" }
        const pName = Str.toLowerCase(p.ident)
        const isFunc = p.end < n && selRaw[p.end] === "("
        if (isDouble) return { _tag: "nomatch" }
        if (
          !isFunc && (
            pName === "root" || pName === "scope" || pName === "first-child" || pName === "last-child" ||
            pName === "only-child" || pName === "first-of-type" || pName === "last-of-type" || pName === "only-of-type"
          )
        ) {
          cls++
          hasSub = true
          i = p.end
          matchedAny = true
        } else if (
          isFunc && (
            pName === "nth-child" || pName === "nth-last-child" || pName === "nth-of-type" ||
            pName === "nth-last-of-type"
          )
        ) {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined) return { _tag: "nomatch" }
          const { anb, ofSel } = pName === "nth-child" || pName === "nth-last-child"
            ? splitNthOf(paren.inner)
            : { anb: paren.inner, ofSel: undefined }
          const ab = parseAnPlusB(anb)
          if (ab === undefined || !matchesAnPlusBOne(ab)) return { _tag: "nomatch" }
          cls++
          if (ofSel !== undefined) {
            let anyOfMatch = false
            let anyOfUnknown = false
            let maxOfSpec: readonly [number, number, number] = [0, 0, 0]
            for (const arg of splitCssSelectors(ofSel)) {
              const s = validateAndMeasureCssSelector(arg, cssNsPrefixes, nesting + 1, false, false, true)
              if (s === undefined) return { _tag: "nomatch" }
              if (
                s[0] > maxOfSpec[0] ||
                (s[0] === maxOfSpec[0] && (s[1] > maxOfSpec[1] || (s[1] === maxOfSpec[1] && s[2] > maxOfSpec[2])))
              ) {
                maxOfSpec = s
              }
              const r = evalRootSelector(arg, defaultCssNs, cssNsPrefixes, nesting + 1, enforceDefaultNs)
              if (r._tag === "match") anyOfMatch = true
              else if (r._tag === "unknown") anyOfUnknown = true
            }
            if (!anyOfMatch) {
              if (anyOfUnknown) hasUnknown = true
              else return { _tag: "nomatch" }
            }
            ids += maxOfSpec[0]
            cls += maxOfSpec[1]
            types += maxOfSpec[2]
          }
          hasSub = true
          i = paren.end
          matchedAny = true
        } else if ((pName === "is" || pName === "where") && isFunc) {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined) return { _tag: "nomatch" }
          let anyMatched = false
          let anyUnknown = false
          let maxValidSpec: readonly [number, number, number] = [0, 0, 0]
          for (const arg of splitCssSelectors(paren.inner)) {
            const argSpec = validateAndMeasureCssSelector(arg, cssNsPrefixes, nesting + 1, false, false, true)
            if (argSpec === undefined) continue
            if (
              argSpec[0] > maxValidSpec[0] ||
              (argSpec[0] === maxValidSpec[0] &&
                (argSpec[1] > maxValidSpec[1] || (argSpec[1] === maxValidSpec[1] && argSpec[2] > maxValidSpec[2])))
            ) {
              maxValidSpec = argSpec
            }
            if (!anyMatched) {
              const r = evalRootSelector(arg, defaultCssNs, cssNsPrefixes, nesting + 1, false)
              if (r._tag === "match") anyMatched = true
              else if (r._tag === "unknown") anyUnknown = true
            }
          }
          if (!anyMatched) {
            if (anyUnknown) hasUnknown = true
            else return { _tag: "nomatch" }
          }
          if (pName === "is") {
            ids += maxValidSpec[0]
            cls += maxValidSpec[1]
            types += maxValidSpec[2]
          }
          hasSub = true
          i = paren.end
          matchedAny = true
        } else if (pName === "not" && isFunc) {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined) return { _tag: "nomatch" }
          let maxValidSpec: readonly [number, number, number] = [0, 0, 0]
          let anyUnknown = false
          for (const arg of splitCssSelectors(paren.inner)) {
            const argSpec = validateAndMeasureCssSelector(arg, cssNsPrefixes, nesting + 1, false, false, true)
            if (argSpec === undefined) return { _tag: "nomatch" }
            if (
              argSpec[0] > maxValidSpec[0] ||
              (argSpec[0] === maxValidSpec[0] &&
                (argSpec[1] > maxValidSpec[1] || (argSpec[1] === maxValidSpec[1] && argSpec[2] > maxValidSpec[2])))
            ) {
              maxValidSpec = argSpec
            }
            const r = evalRootSelector(arg, defaultCssNs, cssNsPrefixes, nesting + 1, false)
            if (r._tag === "match") return { _tag: "nomatch" }
            if (r._tag === "unknown") anyUnknown = true
          }
          if (anyUnknown) hasUnknown = true
          ids += maxValidSpec[0]
          cls += maxValidSpec[1]
          types += maxValidSpec[2]
          hasSub = true
          i = paren.end
          matchedAny = true
        } else if (pName === "has" && isFunc) {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined) return { _tag: "nomatch" }
          let maxValidSpec: readonly [number, number, number] = [0, 0, 0]
          let anyMatch = false
          let anyUnknown = false
          for (const arg of splitCssSelectors(paren.inner)) {
            const argSpec = validateAndMeasureCssSelector(arg, cssNsPrefixes, nesting + 1, true, true, true)
            if (argSpec === undefined) return { _tag: "nomatch" }
            if (
              argSpec[0] > maxValidSpec[0] ||
              (argSpec[0] === maxValidSpec[0] &&
                (argSpec[1] > maxValidSpec[1] || (argSpec[1] === maxValidSpec[1] && argSpec[2] > maxValidSpec[2])))
            ) {
              maxValidSpec = argSpec
            }
            const r = evalRelativeHasArg(arg, defaultCssNs, cssNsPrefixes)
            if (r === "match") anyMatch = true
            else if (r === "unknown") anyUnknown = true
          }
          if (!anyMatch) {
            if (anyUnknown) hasUnknown = true
            else return { _tag: "nomatch" }
          }
          ids += maxValidSpec[0]
          cls += maxValidSpec[1]
          types += maxValidSpec[2]
          hasSub = true
          i = paren.end
          matchedAny = true
        } else if (!isFunc && pName === "empty") {
          if (svgDomRoot.children.length > 0 || svgDomRoot.hasText) return { _tag: "nomatch" }
          if (svgDomRoot.childrenTruncated) hasUnknown = true
          cls++
          hasSub = true
          i = p.end
          matchedAny = true
        } else if (
          !isFunc && (
            pName === "any-link" || pName === "link" || pName === "visited" ||
            staticFalseAlwaysPseudoClasses.has(pName) || staticFalseSvgOnlyPseudoClasses.has(pName)
          )
        ) {
          return { _tag: "nomatch" }
        } else if (!isFunc && staticTrueSvgPseudoClasses.has(pName)) {
          cls++
          hasSub = true
          i = p.end
          matchedAny = true
        } else if (isFunc && pName === "lang") {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined || !matchesLangSelector(svgDomRoot, paren.inner)) return { _tag: "nomatch" }
          cls++
          hasSub = true
          i = paren.end
          matchedAny = true
        } else if (isFunc && pName === "dir") {
          const paren = readBalancedParens(selRaw, p.end)
          const d = paren !== undefined ? parseDirArg(paren.inner) : undefined
          if (paren === undefined || d === undefined || d !== getNodeDir(svgDomRoot)) return { _tag: "nomatch" }
          cls++
          hasSub = true
          i = paren.end
          matchedAny = true
        } else if (isFunc) {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined) return { _tag: "nomatch" }
          hasUnknown = true
          hasSub = true
          i = paren.end
          matchedAny = true
        } else {
          hasUnknown = true
          hasSub = true
          i = p.end
          matchedAny = true
        }
      } else {
        if (hasTypeOrUniv || hasSub) return { _tag: "nomatch" }
        hasTypeOrUniv = true
        const t = readCssIdent(selRaw, i)
        if (t === undefined) return { _tag: "nomatch" }
        const afterIdent = skipCommentsFrom(t.end)
        if (afterIdent < n && selRaw[afterIdent] === "|") {
          if (cssNsPrefixes.get(t.ident) !== svgNs) return { _tag: "nomatch" }
          hasExplicitNs = true
          i = skipCommentsFrom(afterIdent + 1)
          if (i < n && selRaw[i] === "*") {
            i++
            matchedAny = true
          } else {
            const local = readCssIdent(selRaw, i)
            if (local === undefined || local.ident !== "svg") return { _tag: "nomatch" }
            types++
            i = local.end
            matchedAny = true
          }
        } else {
          if (t.ident !== "svg" || (defaultCssNs !== undefined && defaultCssNs !== svgNs)) return { _tag: "nomatch" }
          types++
          i = t.end
          matchedAny = true
        }
      }
    }
    if (!matchedAny) return { _tag: "nomatch" }
    if (enforceDefaultNs && !hasExplicitNs && defaultCssNs !== undefined && defaultCssNs !== svgNs) {
      return { _tag: "nomatch" }
    }
    return hasUnknown ? { _tag: "unknown" } : { _tag: "match", spec: [ids, cls, types] }
  }
  const matchRootSelector = (
    selRaw: string,
    defaultCssNs: string | undefined,
    cssNsPrefixes: ReadonlyMap<string, string>
  ): readonly [number, number, number] | undefined => {
    const r = evalRootSelector(selRaw, defaultCssNs, cssNsPrefixes)
    return r._tag === "match" ? r.spec : undefined
  }
  const knownNonFuncPseudoClasses: ReadonlySet<string> = new Set([
    "root",
    "hover",
    "active",
    "focus",
    "focus-visible",
    "focus-within",
    "visited",
    "link",
    "any-link",
    "local-link",
    "target",
    "target-within",
    "enabled",
    "disabled",
    "checked",
    "indeterminate",
    "default",
    "empty",
    "first-child",
    "last-child",
    "only-child",
    "first-of-type",
    "last-of-type",
    "only-of-type",
    "scope",
    "defined",
    "valid",
    "invalid",
    "in-range",
    "out-of-range",
    "required",
    "optional",
    "read-only",
    "read-write",
    "placeholder-shown",
    "autofill",
    "user-valid",
    "user-invalid",
    "fullscreen",
    "modal",
    "picture-in-picture",
    "popover-open",
    "playing",
    "paused",
    "seeking",
    "buffering",
    "stalled",
    "muted",
    "volume-locked"
  ])
  const knownFuncPseudoClasses: ReadonlySet<string> = new Set([
    "is",
    "where",
    "not",
    "has",
    "nth-child",
    "nth-last-child",
    "nth-of-type",
    "nth-last-of-type",
    "lang",
    "dir"
  ])
  const knownNonFuncPseudoElements: ReadonlySet<string> = new Set([
    "before",
    "after",
    "first-line",
    "first-letter",
    "selection",
    "marker",
    "placeholder",
    "backdrop"
  ])
  const knownLegacySingleColonPseudoElements: ReadonlySet<string> = new Set([
    "before",
    "after",
    "first-line",
    "first-letter"
  ])
  const knownFuncPseudoElements: ReadonlySet<string> = new Set([
    "part",
    "slotted"
  ])
  const validateAndMeasureCssSelector = (
    selRaw: string,
    cssNsPrefixes: ReadonlyMap<string, string>,
    nesting = 0,
    allowLeadingCombinator = false,
    inHas = false,
    inLogical = false
  ): readonly [number, number, number] | undefined => {
    if (nesting > 16) return undefined
    const n = selRaw.length
    let i = 0
    const skipCommentsFrom = (k: number): number => {
      let j = k
      while (j + 1 < n && selRaw[j] === "/" && selRaw[j + 1] === "*") {
        const end = findAfter(selRaw, "*/", j + 2)
        if (end < 0) return n
        j = end + 2
      }
      return j
    }
    let expectCompound = true
    let atStart = true
    let hasTypeOrUniv = false
    let hasSub = false
    let ids = 0
    let cls = 0
    let types = 0
    while (i < n) {
      const ch = selRaw[i]!
      if (isCssWs(ch)) {
        hasTypeOrUniv = false
        hasSub = false
        i++
      } else if (ch === "/" && i + 1 < n && selRaw[i + 1] === "*") {
        const end = findAfter(selRaw, "*/", i + 2)
        if (end < 0) return undefined
        i = end + 2
      } else if (ch === ">" || ch === "+" || ch === "~") {
        if (expectCompound) {
          if (!atStart || !allowLeadingCombinator) return undefined
          atStart = false
          i++
          continue
        }
        expectCompound = true
        hasTypeOrUniv = false
        hasSub = false
        i++
      } else if (ch === "[") {
        const parsedAttr = parseAttrSelector(selRaw, i, cssNsPrefixes)
        if (parsedAttr === undefined) return undefined
        atStart = false
        expectCompound = false
        hasSub = true
        cls++
        i = parsedAttr.end
      } else if (ch === ".") {
        const c = readCssIdent(selRaw, skipCommentsFrom(i + 1))
        if (c === undefined) return undefined
        atStart = false
        expectCompound = false
        hasSub = true
        cls++
        i = c.end
      } else if (ch === "#") {
        const id = readCssIdent(selRaw, i + 1)
        if (id === undefined) return undefined
        atStart = false
        expectCompound = false
        hasSub = true
        ids++
        i = id.end
      } else if (ch === ":") {
        let pStart = skipCommentsFrom(i + 1)
        const isDouble = pStart < n && selRaw[pStart] === ":"
        if (isDouble) pStart = skipCommentsFrom(pStart + 1)
        const p = readCssIdent(selRaw, pStart)
        if (p === undefined) return undefined
        const pName = Str.toLowerCase(p.ident)
        const isFunc = p.end < n && selRaw[p.end] === "("
        if (inHas && pName === "has") return undefined
        if ((inHas || inLogical) && (isDouble || knownLegacySingleColonPseudoElements.has(pName))) return undefined
        if (isDouble) {
          if (isFunc ? !knownFuncPseudoElements.has(pName) : !knownNonFuncPseudoElements.has(pName)) return undefined
        } else if (isFunc) {
          if (!knownFuncPseudoClasses.has(pName)) return undefined
        } else {
          if (!knownNonFuncPseudoClasses.has(pName) && !knownLegacySingleColonPseudoElements.has(pName)) {
            return undefined
          }
        }
        atStart = false
        expectCompound = false
        hasSub = true
        if ((pName === "is" || pName === "where") && isFunc) {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined) return undefined
          if (pName === "is") {
            let maxS: readonly [number, number, number] = [0, 0, 0]
            for (const arg of splitCssSelectors(paren.inner)) {
              const s = validateAndMeasureCssSelector(arg, cssNsPrefixes, nesting + 1, false, inHas, true)
              if (
                s !== undefined && (
                  s[0] > maxS[0] || (s[0] === maxS[0] && (s[1] > maxS[1] || (s[1] === maxS[1] && s[2] > maxS[2])))
                )
              ) {
                maxS = s
              }
            }
            ids += maxS[0]
            cls += maxS[1]
            types += maxS[2]
          }
          i = paren.end
        } else if (isFunc) {
          const paren = readBalancedParens(selRaw, p.end)
          if (paren === undefined) return undefined
          if (pName === "not" || pName === "has") {
            let maxS: readonly [number, number, number] = [0, 0, 0]
            for (const arg of splitCssSelectors(paren.inner)) {
              const s = validateAndMeasureCssSelector(
                arg,
                cssNsPrefixes,
                nesting + 1,
                pName === "has",
                inHas || pName === "has",
                true
              )
              if (s === undefined) return undefined
              if (
                s[0] > maxS[0] || (s[0] === maxS[0] && (s[1] > maxS[1] || (s[1] === maxS[1] && s[2] > maxS[2])))
              ) {
                maxS = s
              }
            }
            ids += maxS[0]
            cls += maxS[1]
            types += maxS[2]
          } else if (
            pName === "nth-child" || pName === "nth-last-child" || pName === "nth-of-type" ||
            pName === "nth-last-of-type"
          ) {
            const { anb, ofSel } = pName === "nth-child" || pName === "nth-last-child"
              ? splitNthOf(paren.inner)
              : { anb: paren.inner, ofSel: undefined }
            if (parseAnPlusB(anb) === undefined) return undefined
            cls++
            if (ofSel !== undefined) {
              let maxS: readonly [number, number, number] = [0, 0, 0]
              for (const arg of splitCssSelectors(ofSel)) {
                const s = validateAndMeasureCssSelector(arg, cssNsPrefixes, nesting + 1, false, inHas, true)
                if (s === undefined) return undefined
                if (
                  s[0] > maxS[0] || (s[0] === maxS[0] && (s[1] > maxS[1] || (s[1] === maxS[1] && s[2] > maxS[2])))
                ) {
                  maxS = s
                }
              }
              ids += maxS[0]
              cls += maxS[1]
              types += maxS[2]
            }
          } else if (pName === "lang") {
            if (parseLangRanges(paren.inner) === undefined) return undefined
            cls++
          } else if (pName === "dir") {
            if (parseDirArg(paren.inner) === undefined) return undefined
            cls++
          } else {
            if (isDouble) types++
            else cls++
          }
          i = paren.end
        } else {
          if (isDouble || knownLegacySingleColonPseudoElements.has(pName)) types++
          else cls++
          i = p.end
        }
      } else if (ch === "*") {
        if (hasTypeOrUniv || hasSub) return undefined
        atStart = false
        expectCompound = false
        hasTypeOrUniv = true
        const afterStar = skipCommentsFrom(i + 1)
        if (afterStar < n && selRaw[afterStar] === "|") {
          const next = skipCommentsFrom(afterStar + 1)
          if (next < n && selRaw[next] === "*") {
            i = next + 1
          } else {
            const loc = readCssIdent(selRaw, next)
            if (loc === undefined) return undefined
            types++
            i = loc.end
          }
        } else {
          i++
        }
      } else if (ch === "|") {
        if (hasTypeOrUniv || hasSub) return undefined
        atStart = false
        expectCompound = false
        hasTypeOrUniv = true
        const next = skipCommentsFrom(i + 1)
        if (next < n && selRaw[next] === "*") {
          i = next + 1
        } else {
          const loc = readCssIdent(selRaw, next)
          if (loc === undefined) return undefined
          types++
          i = loc.end
        }
      } else if (/[a-zA-Z_-]/.test(ch) || ch === "\\" || ch > "\u007f") {
        if (hasTypeOrUniv || hasSub) return undefined
        const id = readCssIdent(selRaw, i)
        if (id === undefined) return undefined
        atStart = false
        expectCompound = false
        hasTypeOrUniv = true
        const j = skipCommentsFrom(id.end)
        if (j < n && selRaw[j] === "|" && selRaw[j + 1] !== "=") {
          if (!cssNsPrefixes.has(id.ident)) return undefined
          const next = skipCommentsFrom(j + 1)
          if (next < n && selRaw[next] === "*") {
            i = next + 1
          } else {
            const loc = readCssIdent(selRaw, next)
            if (loc === undefined) return undefined
            types++
            i = loc.end
          }
        } else {
          types++
          i = id.end
        }
      } else {
        return undefined
      }
    }
    return expectCompound ? undefined : [ids, cls, types]
  }
  const isInvalidCssSelector = (selRaw: string, cssNsPrefixes: ReadonlyMap<string, string>): boolean =>
    validateAndMeasureCssSelector(selRaw, cssNsPrefixes) === undefined
  const splitCssSelectors = (selText: string): ReadonlyArray<string> => {
    const parts: Array<string> = []
    let start = 0
    let i = 0
    const n = selText.length
    let depth = 0
    while (i < n) {
      const ch = selText[i]!
      if (ch === "\\" && i + 1 < n) {
        i += 2
      } else if (ch === "/" && i + 1 < n && selText[i + 1] === "*") {
        const end = findAfter(selText, "*/", i + 2)
        if (end < 0) break
        i = end + 2
      } else if (ch === "\"" || ch === "'") {
        const q = ch
        i++
        while (i < n) {
          const sc = selText[i]!
          i++
          if (sc === "\\" && i < n) i++
          else if (sc === q) break
        }
      } else if (ch === "(" || ch === "[") {
        depth++
        i++
      } else if (ch === ")" || ch === "]") {
        if (depth > 0) depth--
        i++
      } else if (ch === "," && depth === 0) {
        parts.push(Str.slice(start, i)(selText))
        i++
        start = i
      } else {
        i++
      }
    }
    parts.push(Str.slice(start)(selText))
    return parts
  }
  const parseCssNamespaceRule = (prelude: string): { readonly prefix?: string; readonly uri: string } | undefined => {
    const n = prelude.length
    let i = 0
    const skip = (): void => {
      while (i < n) {
        if (isCssWs(prelude[i]!)) i++
        else if (prelude[i] === "/" && i + 1 < n && prelude[i + 1] === "*") {
          const end = findAfter(prelude, "*/", i + 2)
          i = end < 0 ? n : end + 2
        } else break
      }
    }
    const readStr = (): string | undefined => {
      const q = prelude[i]
      if (q !== "\"" && q !== "'") return undefined
      i++
      const out: Array<string> = []
      while (i < n) {
        const c = prelude[i]!
        i++
        if (c === "\\" && i < n) {
          out.push(prelude[i]!)
          i++
        } else if (c === q) return Arr.join(out, "")
        else out.push(c)
      }
      return undefined
    }
    const readUrlOrStr = (): string | undefined => {
      if (i >= n) return undefined
      if (prelude[i] === "\"" || prelude[i] === "'") return readStr()
      const id = readCssIdent(prelude, i)
      if (id === undefined || Str.toLowerCase(id.ident) !== "url" || prelude[id.end] !== "(") return undefined
      i = id.end + 1
      skip()
      if (i < n && (prelude[i] === "\"" || prelude[i] === "'")) {
        const s = readStr()
        skip()
        if (s === undefined || prelude[i] !== ")") return undefined
        i++
        return s
      }
      const start = i
      while (i < n && prelude[i] !== ")") {
        if (prelude[i] === "\\" && i + 1 < n) i += 2
        else i++
      }
      if (i >= n) return undefined
      const raw = trimCssSep(Str.slice(start, i)(prelude))
      i++
      return raw
    }
    skip()
    if (i >= n) return undefined
    const direct = readUrlOrStr()
    if (direct !== undefined) return { uri: direct }
    const pfx = readCssIdent(prelude, i)
    if (pfx === undefined) return undefined
    i = pfx.end
    skip()
    const uri = readUrlOrStr()
    if (uri === undefined) return undefined
    return { prefix: pfx.ident, uri }
  }
  const parseStyleSheet = (
    css: string,
    nesting = 0,
    parentDefaultNs?: string,
    parentPrefixes?: ReadonlyMap<string, string>
  ): void => {
    if (nesting > 16) return
    let defaultCssNs = parentDefaultNs
    const cssNsPrefixes = new Map<string, string>(parentPrefixes)
    let allowNamespace = nesting === 0
    let pos = 0
    const len = css.length
    const skipWsAndComments = (): void => {
      while (pos < len) {
        if (isCssWs(css[pos]!)) {
          pos++
        } else if (css[pos] === "/" && pos + 1 < len && css[pos + 1] === "*") {
          const end = findAfter(css, "*/", pos + 2)
          pos = end < 0 ? len : end + 2
        } else {
          break
        }
      }
    }
    const trySkipUnquotedUrl = (): boolean => {
      const c = css[pos]!
      if (c !== "u" && c !== "U" && c !== "\\") return false
      if (pos > 0 && /[a-zA-Z0-9_-]/.test(css[pos - 1]!)) return false
      const id = readCssIdent(css, pos)
      if (id === undefined || id.end >= len || css[id.end] !== "(" || Str.toLowerCase(id.ident) !== "url") return false
      let j = id.end + 1
      while (j < len && isCssWs(css[j]!)) j++
      if (j < len && (css[j] === "\"" || css[j] === "'")) return false
      while (j < len && css[j] !== ")") {
        if (css[j] === "\\" && j + 1 < len) j += 2
        else j++
      }
      pos = j < len ? j + 1 : len
      return true
    }
    const readBlock = (): string => {
      const start = pos
      let depth = 1
      let parenDepth = 0
      while (pos < len && depth > 0) {
        const c = css[pos]!
        if (c === "\\" && pos + 1 < len) {
          pos += 2
          continue
        }
        if (c === "/" && pos + 1 < len && css[pos + 1] === "*") {
          const end = findAfter(css, "*/", pos + 2)
          pos = end < 0 ? len : end + 2
          continue
        }
        if (c === "\"" || c === "'") {
          const q = c
          pos++
          while (pos < len) {
            const sc = css[pos]!
            pos++
            if (sc === "\\" && pos < len) pos++
            else if (sc === q) break
          }
          continue
        }
        if (trySkipUnquotedUrl()) continue
        if (c === "(") {
          parenDepth++
          pos++
          continue
        }
        if (c === ")") {
          if (parenDepth > 0) parenDepth--
          pos++
          continue
        }
        if (parenDepth === 0) {
          if (c === "{") depth++
          else if (c === "}") depth--
        }
        if (depth > 0) pos++
      }
      const text = Str.slice(start, pos)(css)
      if (pos < len && css[pos] === "}") pos++
      return text
    }
    while (pos < len) {
      skipWsAndComments()
      if (pos >= len) break
      if (css[pos] === "@") {
        const atId = readCssIdent(css, pos + 1)
        const atName = atId !== undefined ? Str.toLowerCase(atId.ident) : ""
        pos = atId !== undefined ? atId.end : pos + 1
        const preludeStart = pos
        let pDepth = 0
        while (pos < len && (pDepth > 0 || (css[pos] !== "{" && css[pos] !== ";"))) {
          const c = css[pos]!
          if (c === "\\" && pos + 1 < len) {
            pos += 2
          } else if (c === "/" && pos + 1 < len && css[pos + 1] === "*") {
            const end = findAfter(css, "*/", pos + 2)
            pos = end < 0 ? len : end + 2
          } else if (c === "\"" || c === "'") {
            const q = c
            pos++
            while (pos < len) {
              const sc = css[pos]!
              pos++
              if (sc === "\\" && pos < len) pos++
              else if (sc === q) break
            }
          } else if (trySkipUnquotedUrl()) {
            // skipped url(...)
          } else if (c === "(" || c === "[") {
            pDepth++
            pos++
          } else if (c === ")" || c === "]") {
            if (pDepth > 0) pDepth--
            pos++
          } else {
            pos++
          }
        }
        const prelude = Str.slice(preludeStart, pos)(css)
        if (pos < len && css[pos] === ";") {
          pos++
          if (atName === "namespace") {
            if (allowNamespace) {
              const ns = parseCssNamespaceRule(prelude)
              if (ns !== undefined) {
                if (ns.prefix === undefined) defaultCssNs = ns.uri
                else cssNsPrefixes.set(ns.prefix, ns.uri)
              }
            }
          } else if (atName !== "charset" && atName !== "import") {
            allowNamespace = false
          }
        } else if (pos < len && css[pos] === "{") {
          allowNamespace = false
          pos++
          const inner = readBlock()
          if (atName === "media" && matchesCssMedia(prelude)) {
            parseStyleSheet(inner, nesting + 1, defaultCssNs, cssNsPrefixes)
          }
        }
        continue
      }
      allowNamespace = false
      const selStart = pos
      while (pos < len && css[pos] !== "{") {
        if (css[pos] === "\\" && pos + 1 < len) {
          pos += 2
        } else if (css[pos] === "/" && pos + 1 < len && css[pos + 1] === "*") {
          const end = findAfter(css, "*/", pos + 2)
          pos = end < 0 ? len : end + 2
        } else if (css[pos] === "\"" || css[pos] === "'") {
          const q = css[pos]!
          pos++
          while (pos < len) {
            const sc = css[pos]!
            pos++
            if (sc === "\\" && pos < len) pos++
            else if (sc === q) break
          }
        } else {
          pos++
        }
      }
      if (pos >= len) break
      const selText = Str.slice(selStart, pos)(css)
      pos++ // skip '{'
      const bodyText = readBlock()
      let bestSpec: readonly [number, number, number] | undefined
      let invalidSelectorList = false
      for (const part of splitCssSelectors(selText)) {
        if (isInvalidCssSelector(part, cssNsPrefixes)) {
          invalidSelectorList = true
          break
        }
        const sp = matchRootSelector(part, defaultCssNs, cssNsPrefixes)
        if (
          sp !== undefined && (
            bestSpec === undefined || sp[0] > bestSpec[0] ||
            (sp[0] === bestSpec[0] && (sp[1] > bestSpec[1] || (sp[1] === bestSpec[1] && sp[2] >= bestSpec[2])))
          )
        ) {
          bestSpec = sp
        }
      }
      if (!invalidSelectorList && bestSpec !== undefined) applyCssDeclBlock(bodyText, 0, bestSpec)
    }
  }
  const svgNsUri = "http://www.w3.org/2000/svg"
  const xhtmlNsUri = "http://www.w3.org/1999/xhtml"
  const nsStack: Array<
    { readonly defaultNs: string | undefined; readonly prefixes: Readonly<Record<string, string>> }
  > = [
    { defaultNs: undefined, prefixes: { xml: "http://www.w3.org/XML/1998/namespace" } }
  ]
  const pushXmlNs = (
    attrsStr: string
  ): { readonly defaultNs: string | undefined; readonly prefixes: Readonly<Record<string, string>> } => {
    const parent = nsStack[nsStack.length - 1]!
    let defaultNs = parent.defaultNs
    let prefixes: Record<string, string> | undefined
    const nsRe = /(?:^|[ \t\r\n])([^ \t\r\n=/>"'<]+)[ \t\r\n]*=[ \t\r\n]*(?:"([^"]*)"|'([^']*)')/g
    let nm: RegExpExecArray | null
    while ((nm = nsRe.exec(attrsStr)) !== null) {
      const k = nm[1]!
      if (k === "xmlns") {
        defaultNs = decodeXmlChars(nm[2] ?? nm[3]) ?? ""
      } else if (Str.startsWith("xmlns:")(k)) {
        if (prefixes === undefined) prefixes = { ...parent.prefixes }
        prefixes[Str.slice(6)(k)] = decodeXmlChars(nm[2] ?? nm[3]) ?? ""
      }
    }
    return { defaultNs, prefixes: prefixes ?? parent.prefixes }
  }
  const collectedStyles: Array<string> = []
  const domStack: Array<SvgDomNode> = []
  let truncatedDepth = 0
  let seenRootSvg = false
  let scanPos = 0
  const headLen = head.length
  while (scanPos < headLen) {
    const lt = findAfter(head, "<", scanPos)
    if (lt < 0) break
    if (lt > scanPos && domStack.length > 0 && truncatedDepth === 0) {
      const top = domStack[domStack.length - 1]!
      top.hasText = true
      const seg = decodeXmlChars(Str.slice(scanPos, lt)(head), true) ?? ""
      if (/[^ \t\r\n\f]/.test(seg)) top.hasNonWsText = true
      const sd = findFirstStrongDir(seg)
      if (sd !== undefined) top.dirItems.push(sd)
    }
    if (Str.startsWith("<!--", lt)(head)) {
      const end = findAfter(head, "-->", lt + 4)
      scanPos = end < 0 ? headLen : end + 3
      continue
    }
    if (Str.startsWith("<![CDATA[", lt)(head)) {
      const end = findAfter(head, "]]>", lt + 9)
      const cEnd = end < 0 ? headLen : end
      if (cEnd > lt + 9 && domStack.length > 0 && truncatedDepth === 0) {
        const top = domStack[domStack.length - 1]!
        top.hasText = true
        const seg = Str.slice(lt + 9, cEnd)(head)
        if (/[^ \t\r\n\f]/.test(seg)) top.hasNonWsText = true
        const sd = findFirstStrongDir(seg)
        if (sd !== undefined) top.dirItems.push(sd)
      }
      scanPos = end < 0 ? headLen : end + 3
      continue
    }
    if (Str.startsWith("<?", lt)(head)) {
      const end = findAfter(head, "?>", lt + 2)
      scanPos = end < 0 ? headLen : end + 2
      continue
    }
    if (Str.startsWith("<!", lt)(head)) {
      const end = findAfter(head, ">", lt + 2)
      scanPos = end < 0 ? headLen : end + 1
      continue
    }
    let tagEnd = lt + 1
    let quote: string | undefined
    while (tagEnd < headLen) {
      const c = head[tagEnd]!
      if (quote !== undefined) {
        if (c === quote) quote = undefined
      } else if (c === "\"" || c === "'") {
        quote = c
      } else if (c === ">") {
        break
      }
      tagEnd++
    }
    if (tagEnd >= headLen) break
    if (head[lt + 1] === "/") {
      if (nsStack.length > 1) nsStack.pop()
      if (truncatedDepth > 0) {
        truncatedDepth--
      } else if (domStack.length > 0) {
        domStack.pop()!.closed = true
      }
      scanPos = tagEnd + 1
      continue
    }
    const openTagStr = Str.slice(lt, tagEnd + 1)(head)
    const openMatch = /^<(?:([^ \t\r\n/>"'<:]+):)?style(?=[\t\r\n />])/.exec(openTagStr)
    let k = tagEnd - 1
    while (k > lt && isCssWs(head[k]!)) k--
    const selfClosing = k > lt && head[k] === "/"
    const elemNameMatch = /^<(?:([^ \t\r\n/>"'<:]+):)?([^ \t\r\n/>"'<:]+)/.exec(openTagStr)
    const spIdx = /[ \t\r\n/>]/.exec(Str.slice(1)(openTagStr))
    const rawElemAttrs = spIdx !== null
      ? Str.slice(1 + spIdx.index, selfClosing ? k - lt : openTagStr.length - 1)(openTagStr)
      : ""
    const curElemNs = pushXmlNs(rawElemAttrs)
    let styleDomNode: SvgDomNode | undefined
    if (elemNameMatch !== null) {
      const elemPrefix = elemNameMatch[1]
      const localName = elemNameMatch[2]!
      const resolvedElemNs = elemPrefix !== undefined
        ? (curElemNs.prefixes[elemPrefix] ?? "")
        : (curElemNs.defaultNs ?? "")
      if (!seenRootSvg && localName === "svg") {
        seenRootSvg = true
        svgDomRoot.ns = resolvedElemNs
        if (selfClosing) svgDomRoot.closed = true
        else domStack.push(svgDomRoot)
      } else if (domStack.length > 0) {
        if (truncatedDepth > 0 || svgDomNodes.length >= 2000) {
          svgDomTruncated = true
          if (truncatedDepth === 0) domStack[domStack.length - 1]!.childrenTruncated = true
          if (!selfClosing && openMatch === null) truncatedDepth++
        } else {
          const parent = domStack[domStack.length - 1]!
          const nodeAttrs = new Map<string, string>()
          const nodeClasses = new Set<string>()
          let nodeId: string | undefined
          const nAttrRe = /(?:^|[ \t\r\n])([^ \t\r\n=/>"'<]+)[ \t\r\n]*=[ \t\r\n]*(?:"([^"]*)"|'([^']*)')/g
          let nam: RegExpExecArray | null
          while ((nam = nAttrRe.exec(rawElemAttrs)) !== null) {
            const ak = nam[1]!
            const av = decodeXmlChars(nam[2] ?? nam[3]) ?? ""
            if (!nodeAttrs.has(ak)) nodeAttrs.set(ak, av)
            if (ak === "id" && nodeId === undefined) nodeId = av
            else if (ak === "class") {
              for (const part of Str.split(/[ \t\r\n\f]+/)(av)) {
                if (part !== "") nodeClasses.add(part)
              }
            }
          }
          const node: SvgDomNode = {
            tag: localName,
            ns: resolvedElemNs,
            nsPrefixes: curElemNs.prefixes,
            id: nodeId,
            classes: nodeClasses,
            attrs: nodeAttrs,
            parent,
            children: [],
            closed: selfClosing || openMatch !== null,
            hasText: false,
            hasNonWsText: false,
            dirItems: [],
            childrenTruncated: false
          }
          parent.children.push(node)
          parent.dirItems.push(node)
          svgDomNodes.push(node)
          if (openMatch !== null && !selfClosing) styleDomNode = node
          if (!selfClosing && openMatch === null) domStack.push(node)
        }
      }
    }
    if (openMatch === null) {
      if (!selfClosing) {
        nsStack.push(curElemNs)
      }
      scanPos = tagEnd + 1
      continue
    }
    const stylePrefix = openMatch[1]
    const closeTagName = stylePrefix !== undefined ? `</${stylePrefix}:style` : "</style"
    const rawOpen = Str.slice(lt + openMatch[0].length, selfClosing ? k : tagEnd)(head)
    const elemNs = pushXmlNs(rawOpen)
    const resolvedNs = stylePrefix !== undefined ? elemNs.prefixes[stylePrefix] : elemNs.defaultNs
    const isStyleNs = stylePrefix !== undefined
      ? resolvedNs === svgNsUri || resolvedNs === xhtmlNsUri
      : resolvedNs === undefined || resolvedNs === svgNsUri || resolvedNs === xhtmlNsUri
    scanPos = tagEnd + 1
    if (selfClosing) continue
    const attrs = rawOpen
    const bodyParts: Array<string> = []
    let textStart = scanPos
    let foundClose = false
    while (scanPos < headLen) {
      const nextLt = findAfter(head, "<", scanPos)
      if (nextLt < 0) break
      if (Str.startsWith("<![CDATA[", nextLt)(head)) {
        if (nextLt > textStart) bodyParts.push(decodeXmlChars(Str.slice(textStart, nextLt)(head), true) ?? "")
        const cEnd = findAfter(head, "]]>", nextLt + 9)
        if (cEnd < 0) {
          bodyParts.push(Str.slice(nextLt + 9)(head))
          scanPos = headLen
          textStart = headLen
          break
        }
        bodyParts.push(Str.slice(nextLt + 9, cEnd)(head))
        scanPos = cEnd + 3
        textStart = scanPos
        continue
      }
      if (Str.startsWith("<!--", nextLt)(head)) {
        if (nextLt > textStart) bodyParts.push(decodeXmlChars(Str.slice(textStart, nextLt)(head), true) ?? "")
        const cEnd = findAfter(head, "-->", nextLt + 4)
        scanPos = cEnd < 0 ? headLen : cEnd + 3
        textStart = scanPos
        continue
      }
      if (Str.startsWith("<?", nextLt)(head)) {
        if (nextLt > textStart) bodyParts.push(decodeXmlChars(Str.slice(textStart, nextLt)(head), true) ?? "")
        const cEnd = findAfter(head, "?>", nextLt + 2)
        scanPos = cEnd < 0 ? headLen : cEnd + 2
        textStart = scanPos
        continue
      }
      if (Str.startsWith(closeTagName, nextLt)(head)) {
        let closeEnd = nextLt + closeTagName.length
        while (closeEnd < headLen && isCssWs(head[closeEnd]!)) closeEnd++
        if (closeEnd < headLen && head[closeEnd] === ">") {
          if (nextLt > textStart) bodyParts.push(decodeXmlChars(Str.slice(textStart, nextLt)(head), true) ?? "")
          scanPos = closeEnd + 1
          foundClose = true
          break
        }
      }
      scanPos = nextLt + 1
    }
    if (!foundClose) break
    const styleBodyStr = Arr.join(bodyParts, "")
    if (styleDomNode !== undefined && styleBodyStr.length > 0) styleDomNode.hasText = true
    if (!isStyleNs) continue
    let styleTypeAttr: string | undefined
    let styleMediaAttr: string | undefined
    const sAttrRe = /(?:^|[ \t\r\n])([^ \t\r\n=/>"'<]+)[ \t\r\n]*=[ \t\r\n]*(?:"([^"]*)"|'([^']*)')/g
    let am: RegExpExecArray | null
    while ((am = sAttrRe.exec(attrs)) !== null) {
      const aName = am[1]!
      const aVal = am[2] ?? am[3]
      if (aName === "type") styleTypeAttr = aVal
      else if (aName === "media") styleMediaAttr = aVal
    }
    if (styleTypeAttr !== undefined) {
      const styleType = Str.toLowerCase(trimCssSep(decodeXmlChars(styleTypeAttr) ?? ""))
      if (styleType !== "" && styleType !== "text/css" && !/^text\/css[ \t\r\n\f]*;/.test(styleType)) continue
    }
    if (styleMediaAttr !== undefined) {
      const mediaVal = decodeXmlChars(styleMediaAttr) ?? ""
      if (!matchesCssMedia(mediaVal)) continue
    }
    collectedStyles.push(styleBodyStr)
  }
  for (const sheet of collectedStyles) parseStyleSheet(sheet)
  const styleDecoded = decodeXmlChars(styleAttr)
  if (styleDecoded !== undefined) applyCssDeclBlock(styleDecoded, 1, [0, 0, 0])
  const stripAttrComments = (s: string): string => {
    const out: Array<string> = []
    let i = 0
    while (i < s.length) {
      if (s[i] === "/" && i + 1 < s.length && s[i + 1] === "*") {
        const end = findAfter(s, "*/", i + 2)
        out.push("\u0000")
        if (end < 0) break
        i = end + 2
      } else {
        out.push(s[i] === "\u0000" ? "\ufffd" : s[i]!)
        i++
      }
    }
    return Arr.join(out, "")
  }
  const resolveEmLength = (raw: string | undefined, emVal: FontSizeVal | undefined): number | undefined => {
    if (raw === undefined || emVal === undefined) return undefined
    const directNum = /^(\+?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?)/i.exec(raw)
    if (directNum !== null) {
      const uId = readCssIdent(raw, directNum[0].length)
      if (uId !== undefined && uId.end === raw.length) {
        const uLow = Str.toLowerCase(uId.ident)
        if (uLow === "em" || uLow === "rem") {
          const r = parseDecimalRat(directNum[1]!, true)
          if (r === undefined) return undefined
          const v = ratToNumber(r[0] * emVal.rat[0], r[1] * emVal.rat[1])
          return Number.isFinite(v) && v > 0 ? v : undefined
        }
      }
    }
    const math = evalCssMathPx(raw, false, emVal.rat)
    return typeof math === "number" ? math : undefined
  }
  const parseAttrLength = (raw: string | undefined, emVal?: FontSizeVal): number | undefined => {
    const decoded = decodeXmlChars(raw)
    if (decoded === undefined) return undefined
    const cleaned = trimCssSep(stripAttrComments(decoded))
    const direct = svgLengthPx(cleaned)
    if (direct !== undefined) return direct
    const fromEm = resolveEmLength(cleaned, emVal)
    if (fromEm !== undefined) return fromEm
    const math = evalCssMathPx(cleaned)
    return typeof math === "number" ? math : undefined
  }
  const attrFontSizeVal = (() => {
    const decoded = decodeXmlChars(fontSizeAttr)
    if (decoded === undefined) return undefined
    const cleaned = trimCssSep(stripAttrComments(decoded))
    const parsed = parseFontSizeVal(cleaned, false, true)
    return typeof parsed === "object" ? parsed : undefined
  })()
  const rootFontSizeVal = styleFontSize === "unknown"
    ? undefined
    : styleFontSize ?? attrFontSizeVal
  const resolvedStyleW = styleW === "auto" ? resolveEmLength(styleWRaw, rootFontSizeVal) : styleW
  const resolvedStyleH = styleH === "auto" ? resolveEmLength(styleHRaw, rootFontSizeVal) : styleH
  const w = styleW === "auto" ? resolvedStyleW : resolvedStyleW ?? parseAttrLength(wAttr, rootFontSizeVal)
  const h = styleH === "auto" ? resolvedStyleH : resolvedStyleH ?? parseAttrLength(hAttr, rootFontSizeVal)
  if (w !== undefined && h !== undefined) return [w, h]
  const vbDecoded = decodeXmlChars(vb)
  if (vbDecoded !== undefined) {
    const parts = Arr.map(Arr.filter(Str.split(/[\s,]+/)(Str.trim(vbDecoded)), Str.isNonEmpty), Number)
    if (
      parts.length === 4 && parts[2]! > 0 && parts[3]! > 0 && Number.isFinite(parts[2]) && Number.isFinite(parts[3])
    ) {
      const minNormal = 2.2250738585072014e-308
      const mulDiv = (a: number, b: number, c: number): number => {
        const q1 = b / c
        if (q1 >= minNormal && Number.isFinite(q1)) {
          const r1 = a * q1
          if (r1 >= minNormal && Number.isFinite(r1)) return r1
        }
        const q2 = a / c
        if (q2 >= minNormal && Number.isFinite(q2)) {
          const r2 = q2 * b
          if (r2 >= minNormal && Number.isFinite(r2)) return r2
        }
        const p = a * b
        if (p >= minNormal && Number.isFinite(p)) return p / c
        const r1 = a * q1
        if (r1 > 0 && Number.isFinite(r1)) return r1
        const r2 = q2 * b
        if (r2 > 0 && Number.isFinite(r2)) return r2
        return p / c
      }
      if (w !== undefined) {
        const dh = mulDiv(w, parts[3]!, parts[2]!)
        return [w, Number.isFinite(dh) && dh > 0 ? dh : 72]
      }
      if (h !== undefined) {
        const dw = mulDiv(h, parts[2]!, parts[3]!)
        return [Number.isFinite(dw) && dw > 0 ? dw : 72, h]
      }
      const vw = parts[2]! * 0.75
      const vh = parts[3]! * 0.75
      return [Number.isFinite(vw) && vw > 0 ? vw : 72, Number.isFinite(vh) && vh > 0 ? vh : 72]
    }
  }
  return [w ?? 72, h ?? 72]
}

const inspectWebpSize = (bytes: Uint8Array, view: DataView): readonly [number, number] => {
  if (bytes.length < 20) return [96, 96]
  const chunk = String.fromCharCode(bytes[12]!, bytes[13]!, bytes[14]!, bytes[15]!)
  if (chunk === "VP8 " && bytes.length >= 30 && bytes[23] === 0x9d && bytes[24] === 0x01 && bytes[25] === 0x2a) {
    const w = view.getUint16(26, true) & 0x3fff
    const h = view.getUint16(28, true) & 0x3fff
    if (w > 0 && h > 0) return [w, h]
  } else if (chunk === "VP8L" && bytes.length >= 25 && bytes[20] === 0x2f) {
    const bits = view.getUint32(21, true)
    const w = (bits & 0x3fff) + 1
    const h = ((bits >>> 14) & 0x3fff) + 1
    return [w, h]
  } else if (chunk === "VP8X" && bytes.length >= 30) {
    const w = (bytes[24]! | (bytes[25]! << 8) | (bytes[26]! << 16)) + 1
    const h = (bytes[27]! | (bytes[28]! << 8) | (bytes[29]! << 16)) + 1
    return [w, h]
  }
  return [96, 96]
}

/** The kind of a picture, and its size in pixels. */
const inspect = (
  bytes: Uint8Array,
  path: string
): readonly [type: string, width: number, height: number] | undefined => {
  const image = tryInspectImage(bytes)
  if (image !== undefined) return [image.contentType, image.width, image.height]
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (startsWith(bytes, "GIF8") && bytes.length > 10) {
    return ["image/gif", view.getUint16(6, true), view.getUint16(8, true)]
  }
  if (startsWith(bytes, "BM") && bytes.length >= 22) {
    const dibSize = view.getUint32(14, true)
    if (dibSize === 12) {
      return ["image/bmp", view.getUint16(18, true), view.getUint16(20, true)]
    }
    if (bytes.length >= 26) {
      return ["image/bmp", Math.abs(view.getInt32(18, true)), Math.abs(view.getInt32(22, true))]
    }
  }
  if (startsWith(bytes, "RIFF") && bytes.length >= 12 && startsWith(bytes.subarray(8), "WEBP")) {
    const [w, h] = inspectWebpSize(bytes, view)
    return ["image/webp", w, h]
  }
  if (/\.svg$/i.test(path)) {
    const [w, h] = inspectSvgSize(bytes)
    return ["image/svg+xml", w, h]
  }
  return undefined
}

/** A picture ready to draw, or `undefined` when browsers do not know its kind. */
export const pictureFile = (bytes: Uint8Array, path: string): PictureFile | undefined => {
  const known = files.get(bytes)
  if (known !== undefined) return known
  const found = inspect(bytes, path)
  if (found !== undefined) {
    const [type, width, height] = found
    const scale = type === "image/svg+xml" ? 1 : 0.75
    const file = {
      href: `data:${type};base64,${Base64.encode(bytes)}`,
      width: width * scale,
      height: height * scale
    }
    files.set(bytes, file)
    return file
  }
  const metafile = decodeMetafile(bytes, path)
  if (metafile !== undefined) {
    const file = {
      href: `data:image/svg+xml;base64,${Base64.encode(new TextEncoder().encode(metafile.svg))}`,
      width: metafile.width,
      height: metafile.height
    }
    files.set(bytes, file)
    return file
  }
  return undefined
}

/** The kind of a picture that cannot be drawn, for messages. */
export const pictureKind = (path: string): string => Str.toUpperCase(/\.(\w+)$/.exec(path)?.[1] ?? "unknown")

const filter = (canvas: Canvas, steps: string): string =>
  canvas.define("filter", ` x="0" y="0" width="1" height="1" color-interpolation-filters="sRGB"`, steps)

const lightRow = "0.2126 0.7152 0.0722 0 0"

export const grayFilter = (canvas: Canvas): string =>
  filter(canvas, `<feColorMatrix values="${lightRow} ${lightRow} ${lightRow} 0 0 0 1 0"/>`)

/** Makes a picture of two colors, one for its dark parts and one for its light ones. */
export const duotoneFilter = (canvas: Canvas, dark: Color, light: Color): string => {
  const row = (from: number, to: number): string => {
    const by = (to - from) / 255
    return `${shown(0.2126 * by, 5)} ${shown(0.7152 * by, 5)} ${shown(0.0722 * by, 5)} 0 ${shown(from / 255, 5)}`
  }
  return filter(
    canvas,
    `<feColorMatrix values="${row(dark.red, light.red)} ${row(dark.green, light.green)} ${
      row(dark.blue, light.blue)
    } 0 0 0 1 0"/>`
  )
}

const everyChannel = (part: string): string =>
  `<feComponentTransfer><feFuncR ${part}/><feFuncG ${part}/><feFuncB ${part}/></feComponentTransfer>`

/** Changes how light a picture is, and its contrast, each from -1 to 1. */
export const lightFilter = (canvas: Canvas, light: number, contrast: number): string => {
  const slope = contrast >= 0 ? 1 / Math.max(0.01, 1 - contrast) : 1 + contrast
  const start = (light + 0.5 - slope * 0.5) + (contrast < 0 ? 0 : light * (slope - 1) * 0.5)
  return filter(canvas, everyChannel(`type="linear" slope="${shown(slope, 4)}" intercept="${shown(start, 4)}"`))
}

export const blackAndWhiteFilter = (canvas: Canvas, threshold: number): string => {
  const steps = 256
  const table = Arr.join(Arr.makeBy(steps, (i) => i / (steps - 1) >= threshold ? "1" : "0"), " ")
  return filter(
    canvas,
    `<feColorMatrix values="${lightRow} ${lightRow} ${lightRow} 0 0 0 1 0"/>${
      everyChannel(`type="discrete" tableValues="${table}"`)
    }`
  )
}
