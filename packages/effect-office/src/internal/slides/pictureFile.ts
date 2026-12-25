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

const isCssWs = (ch: string): boolean => ch === " " || ch === "\t" || ch === "\n" || ch === "\r" || ch === "\f"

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
  const out: Array<string> = []
  let i = start
  const n = src.length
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
    } else if (/[a-zA-Z0-9_-]/.test(ch)) {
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

const evalCssMathPx = (raw: string): number | "auto" | undefined => {
  const expr = trimCssSep(raw)
  if (expr === "") return undefined
  type Rat = readonly [bigint, bigint]
  type MathAst =
    | { readonly _tag: "num"; readonly rat: Rat }
    | { readonly _tag: "len"; readonly rat: Rat; readonly unit: string | undefined }
    | { readonly _tag: "bin"; readonly op: "+" | "-" | "*" | "/"; readonly left: MathAst; readonly right: MathAst }
    | { readonly _tag: "fn"; readonly name: "min" | "max"; readonly args: ReadonlyArray<MathAst> }
    | {
      readonly _tag: "clamp"
      readonly min: MathAst | undefined
      readonly val: MathAst
      readonly max: MathAst | undefined
    }
  type ParsedNode = { readonly ast: MathAst; readonly isLength: boolean }
  const relUnits = new Set<string>()
  const absConstants: Array<Rat> = []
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
  const parseMathFn = (depth: number): ParsedNode | undefined => {
    if (depth > 64) return undefined
    skipSep()
    if (pos >= n) return undefined
    const id = readCssIdent(expr, pos)
    if (id === undefined || id.end >= n || expr[id.end] !== "(") return undefined
    const fnName = Str.toLowerCase(id.ident)
    if (fnName !== "calc" && fnName !== "min" && fnName !== "max" && fnName !== "clamp") return undefined
    pos = id.end + 1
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
      if (minArg !== undefined && minArg.isLength !== valArg.isLength) return undefined
      if (maxArg !== undefined && maxArg.isLength !== valArg.isLength) return undefined
      return {
        ast: { _tag: "clamp", min: minArg?.ast, val: valArg.ast, max: maxArg?.ast },
        isLength: valArg.isLength
      }
    }
    const first = args[0]
    if (first === undefined) return undefined
    const astArgs: Array<MathAst> = [first.ast]
    for (let i = 1; i < args.length; i++) {
      const a = args[i]
      if (a === undefined || a.isLength !== first.isLength) return undefined
      astArgs.push(a.ast)
    }
    return { ast: { _tag: "fn", name: fnName === "min" ? "min" : "max", args: astArgs }, isLength: first.isLength }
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
      if (right === undefined || left.isLength !== right.isLength) return undefined
      left = { ast: { _tag: "bin", op, left: left.ast, right: right.ast }, isLength: left.isLength }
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
      if (op === "*") {
        if (left.isLength && right.isLength) return undefined
        left = {
          ast: { _tag: "bin", op: "*", left: left.ast, right: right.ast },
          isLength: left.isLength || right.isLength
        }
      } else {
        if (right.isLength) return undefined
        left = { ast: { _tag: "bin", op: "/", left: left.ast, right: right.ast }, isLength: left.isLength }
      }
    }
    return left
  }
  const parseFactor = (depth: number): ParsedNode | undefined => {
    if (depth > 64) return undefined
    skipSep()
    if (pos >= n) return undefined
    const fnPeek = readCssIdent(expr, pos)
    if (fnPeek !== undefined && fnPeek.end < n && expr[fnPeek.end] === "(") {
      const fnLower = Str.toLowerCase(fnPeek.ident)
      if (fnLower === "calc" || fnLower === "min" || fnLower === "max" || fnLower === "clamp") {
        return parseMathFn(depth)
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
    if (pos < n && expr[pos] === "%") {
      pos++
      const r = reduceRat(rat[0], rat[1])
      if (r === undefined) return undefined
      if (r[0] !== 0n) relUnits.add("%")
      return { ast: { _tag: "len", rat: r, unit: r[0] === 0n ? undefined : "%" }, isLength: true }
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
      return { ast: { _tag: "num", rat: r }, isLength: false }
    }
    const unit = Str.toLowerCase(rawUnit)
    if (
      unit === "em" || unit === "rem" || unit === "ex" || unit === "ch" ||
      unit === "vw" || unit === "vh" || unit === "vmin" || unit === "vmax"
    ) {
      const r = reduceRat(rat[0], rat[1])
      if (r === undefined) return undefined
      if (r[0] !== 0n) relUnits.add(unit)
      return { ast: { _tag: "len", rat: r, unit: r[0] === 0n ? undefined : unit }, isLength: true }
    }
    const uRat = cssUnitToPtRat(unit)
    if (uRat === undefined) return undefined
    const r = reduceRat(rat[0] * uRat[0], rat[1] * uRat[1])
    if (r === undefined) return undefined
    if (r[0] > 0n) absConstants.push(r)
    else if (r[0] < 0n) absConstants.push([-r[0], r[1]])
    return { ast: { _tag: "len", rat: r, unit: undefined }, isLength: true }
  }
  const evalAst = (node: MathAst, env: ReadonlyMap<string, Rat>): Rat | undefined => {
    if (node._tag === "num") return node.rat
    if (node._tag === "len") {
      if (node.unit === undefined) return node.rat
      const uVal = env.get(node.unit) ?? [0n, 1n]
      return reduceRat(node.rat[0] * uVal[0], node.rat[1] * uVal[1])
    }
    if (node._tag === "bin") {
      const l = evalAst(node.left, env)
      const r = evalAst(node.right, env)
      if (l === undefined || r === undefined) return undefined
      if (node.op === "+") return reduceRat(l[0] * r[1] + r[0] * l[1], l[1] * r[1])
      if (node.op === "-") return reduceRat(l[0] * r[1] - r[0] * l[1], l[1] * r[1])
      if (node.op === "*") return reduceRat(l[0] * r[0], l[1] * r[1])
      if (r[0] === 0n) return undefined
      return reduceRat(l[0] * r[1], l[1] * r[0])
    }
    if (node._tag === "fn") {
      let best = evalAst(node.args[0]!, env)
      if (best === undefined) return undefined
      for (let i = 1; i < node.args.length; i++) {
        const cur = evalAst(node.args[i]!, env)
        if (cur === undefined) return undefined
        const c = cmpRat(cur, best)
        if (node.name === "min" ? c < 0 : c > 0) best = cur
      }
      return best
    }
    const v = evalAst(node.val, env)
    if (v === undefined) return undefined
    let res = v
    if (node.max !== undefined) {
      const hi = evalAst(node.max, env)
      if (hi === undefined) return undefined
      if (cmpRat(hi, res) < 0) res = hi
    }
    if (node.min !== undefined) {
      const lo = evalAst(node.min, env)
      if (lo === undefined) return undefined
      if (cmpRat(lo, res) > 0) res = lo
    }
    return res
  }
  const parsed = parseMathFn(0)
  skipSep()
  if (parsed === undefined || !parsed.isLength || pos !== n) return undefined
  const zeroEnv = new Map<string, Rat>()
  const baseVal = evalAst(parsed.ast, zeroEnv)
  if (baseVal === undefined) return undefined
  if (relUnits.size > 0) {
    // A continuous piecewise-linear CSS math expression over non-negative relative units is an
    // absolute constant iff it evaluates to baseVal across all breakpoints and extreme probes.
    let minPos: Rat | undefined
    let maxPos: Rat | undefined
    for (const c of absConstants) {
      if (minPos === undefined || cmpRat(c, minPos) < 0) minPos = c
      if (maxPos === undefined || cmpRat(c, maxPos) > 0) maxPos = c
    }
    const probes: Array<Rat> = [[1n, 1n], [17n, 1n]]
    if (minPos !== undefined) {
      const halfMin = reduceRat(minPos[0], minPos[1] * 2n)
      if (halfMin !== undefined) probes.push(halfMin)
    }
    if (maxPos !== undefined) {
      const big = reduceRat(maxPos[0] * 1024n + maxPos[1], maxPos[1])
      if (big !== undefined) probes.push(big)
    } else {
      probes.push([1000000n, 1n])
    }
    for (let i = 0; i < Math.min(absConstants.length, 8); i++) {
      probes.push(absConstants[i]!)
      if (i + 1 < Math.min(absConstants.length, 8)) {
        const a = absConstants[i]!
        const b = absConstants[i + 1]!
        const mid = reduceRat(a[0] * b[1] + b[0] * a[1], a[1] * b[1] * 2n)
        if (mid !== undefined) probes.push(mid)
      }
    }
    const units = Array.from(relUnits)
    for (const u of units) {
      for (const p of probes) {
        const env = new Map<string, Rat>([[u, p]])
        const v = evalAst(parsed.ast, env)
        if (v === undefined || cmpRat(v, baseVal) !== 0) return "auto"
      }
    }
    if (units.length > 1) {
      for (let pi = 0; pi < probes.length; pi++) {
        const env = new Map<string, Rat>()
        for (let ui = 0; ui < units.length; ui++) {
          env.set(units[ui]!, probes[(pi + ui) % probes.length]!)
        }
        const v = evalAst(parsed.ast, env)
        if (v === undefined || cmpRat(v, baseVal) !== 0) return "auto"
      }
    }
  }
  if (baseVal[0] <= 0n) return undefined
  const finalPt = ratToNumber(baseVal[0], baseVal[1])
  if (!Number.isFinite(finalPt) || finalPt <= 0) return undefined
  return finalPt
}

const svgLengthPx = (raw: string | undefined): number | undefined => {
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
  return Number.isFinite(res) && res > 0 ? res : undefined
}

const decodeXmlChars = (s: string | undefined): string | undefined => {
  if (s === undefined) return undefined
  // XML 1.0 §3.3.3 Attribute-Value Normalization: literal CR/LF/TAB become space BEFORE entity expansion
  const norm = Str.replace(/\r\n|[\r\n\t]/g, " ")(s)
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
    : "utf-8"
  const head = new TextDecoder(encoding, { fatal: false }).decode(bytes.subarray(0, 262144))
  const tag = findSvgOpenTag(head)
  if (tag === undefined) return [72, 72]
  let wAttr: string | undefined
  let hAttr: string | undefined
  let vb: string | undefined
  let styleAttr: string | undefined
  const attrRe = /(?:^|[ \t\r\n])([^ \t\r\n=/>"'<]+)[ \t\r\n]*=[ \t\r\n]*(?:"([^"]*)"|'([^']*)')/g
  let m: RegExpExecArray | null
  while ((m = attrRe.exec(tag)) !== null) {
    const name = m[1]!
    const val = m[2] ?? m[3]
    if (name === "width") wAttr = val
    else if (name === "height") hAttr = val
    else if (name === "viewBox") vb = val
    else if (name === "style") styleAttr = val
  }
  let styleW: number | "auto" | undefined
  let styleH: number | "auto" | undefined
  let styleWImp = false
  let styleHImp = false
  const styleDecoded = decodeXmlChars(styleAttr)
  if (styleDecoded !== undefined) {
    for (const decl of splitCssDeclarations(styleDecoded)) {
      const colon = Str.indexOf(":")(decl)
      if (Option.isNone(colon)) continue
      const propRaw = unescapeCssIdent(trimCssSep(Str.slice(0, colon.value)(decl)))
      if (propRaw === undefined) continue
      const prop = Str.toLowerCase(propRaw)
      if (prop !== "width" && prop !== "height") continue
      const rawVal = trimCssSep(Str.slice(colon.value + 1)(decl))
      const bang = Str.indexOf("!")(rawVal)
      let imp = false
      let valStr = rawVal
      if (Option.isSome(bang)) {
        const impRaw = unescapeCssIdent(trimCssSep(Str.slice(bang.value + 1)(rawVal)))
        if (impRaw === undefined || Str.toLowerCase(impRaw) !== "important") continue
        imp = true
        valStr = trimCssSep(Str.slice(0, bang.value)(rawVal))
      }
      const kwId = readCssIdent(valStr, 0)
      const kw = kwId !== undefined && kwId.end === valStr.length ? Str.toLowerCase(kwId.ident) : ""
      let isRelative = false
      const relNum = /^\+?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?/i.exec(valStr)
      if (relNum !== null) {
        const unitRest = Str.slice(relNum[0].length)(valStr)
        if (unitRest === "%") {
          isRelative = true
        } else {
          const uId = readCssIdent(unitRest, 0)
          if (uId !== undefined && uId.end === unitRest.length) {
            const u = Str.toLowerCase(uId.ident)
            isRelative = u === "em" || u === "rem" || u === "ex" || u === "ch" || u === "vw" || u === "vh" ||
              u === "vmin" || u === "vmax"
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
        if (imp || !styleWImp) {
          styleW = parsedVal
          if (imp) styleWImp = true
        }
      } else if (imp || !styleHImp) {
        styleH = parsedVal
        if (imp) styleHImp = true
      }
    }
  }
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
  const parseAttrLength = (raw: string | undefined): number | undefined => {
    const decoded = decodeXmlChars(raw)
    if (decoded === undefined) return undefined
    const cleaned = trimCssSep(stripAttrComments(decoded))
    const direct = svgLengthPx(cleaned)
    if (direct !== undefined) return direct
    const math = evalCssMathPx(cleaned)
    return typeof math === "number" ? math : undefined
  }
  const w = styleW === "auto" ? undefined : styleW ?? parseAttrLength(wAttr)
  const h = styleH === "auto" ? undefined : styleH ?? parseAttrLength(hAttr)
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
