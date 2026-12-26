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
    if (cssRelativeLengthUnits.has(unit)) {
      const r = reduceRat(rat[0], rat[1])
      if (r === undefined) return undefined
      if (r[0] !== 0n) relUnits.add(unit)
      return { ast: { _tag: "len", rat: r, unit: r[0] === 0n ? undefined : unit }, isLength: true }
    }
    const uRat = cssUnitToPtRat(unit)
    if (uRat === undefined) return undefined
    const r = reduceRat(rat[0] * uRat[0], rat[1] * uRat[1])
    if (r === undefined) return undefined
    return { ast: { _tag: "len", rat: r, unit: undefined }, isLength: true }
  }
  const addRat = (a: Rat, b: Rat): Rat | undefined => reduceRat(a[0] * b[1] + b[0] * a[1], a[1] * b[1])
  const subRat = (a: Rat, b: Rat): Rat | undefined => reduceRat(a[0] * b[1] - b[0] * a[1], a[1] * b[1])
  const mulRat = (a: Rat, b: Rat): Rat | undefined => reduceRat(a[0] * b[0], a[1] * b[1])
  const divRat = (a: Rat, b: Rat): Rat | undefined => (b[0] === 0n ? undefined : reduceRat(a[0] * b[1], a[1] * b[0]))
  const evalConst = (node: MathAst): Rat | undefined => {
    if (node._tag === "num") return node.rat
    if (node._tag === "len") return node.unit === undefined ? node.rat : [0n, 1n]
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
      let best = evalConst(node.args[0]!)
      if (best === undefined) return undefined
      for (let i = 1; i < node.args.length; i++) {
        const cur = evalConst(node.args[i]!)
        if (cur === undefined) return undefined
        const c = cmpRat(cur, best)
        if (node.name === "min" ? c < 0 : c > 0) best = cur
      }
      return best
    }
    const v = evalConst(node.val)
    if (v === undefined) return undefined
    let res = v
    if (node.max !== undefined) {
      const hi = evalConst(node.max)
      if (hi === undefined) return undefined
      if (cmpRat(hi, res) < 0) res = hi
    }
    if (node.min !== undefined) {
      const lo = evalConst(node.min)
      if (lo === undefined) return undefined
      if (cmpRat(lo, res) > 0) res = lo
    }
    return res
  }
  const parsed = parseMathFn(0)
  skipSep()
  if (parsed === undefined || !parsed.isLength || pos !== n) return undefined
  // Validate arithmetic (including division by zero) and compute value at u_i = 0.
  const baseVal = evalConst(parsed.ast)
  if (baseVal === undefined) return undefined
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
        const r = evalConst(node.right)
        if (r === undefined || r[0] === 0n) return undefined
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
    const pwl = evalPwl(parsed.ast)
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
        const r = evalConst(node.right)
        if (r === undefined || r[0] === 0n) return undefined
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
    const branches = evalMulti(parsed.ast, [])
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
  let styleWPrio: CssPrio | undefined
  let styleHPrio: CssPrio | undefined
  let declOrder = 0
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
      if (prop !== "width" && prop !== "height" && prop !== "all") continue
      const rawVal = trimCssSep(Str.slice(colon.value + 1)(decl))
      const bang = Str.indexOf("!")(rawVal)
      let imp = 0
      let valStr = rawVal
      if (Option.isSome(bang)) {
        const impRaw = unescapeCssIdent(trimCssSep(Str.slice(bang.value + 1)(rawVal)))
        if (impRaw === undefined || Str.toLowerCase(impRaw) !== "important") continue
        imp = 1
        valStr = trimCssSep(Str.slice(0, bang.value)(rawVal))
      }
      const kwId = readCssIdent(valStr, 0)
      const kw = kwId !== undefined && kwId.end === valStr.length ? Str.toLowerCase(kwId.ident) : ""
      const prio: CssPrio = [imp, inline, spec[0], spec[1], spec[2], declOrder++]
      if (prop === "all") {
        if (kw === "initial" || kw === "unset" || kw === "inherit" || kw === "revert" || kw === "revert-layer") {
          if (prioGe(prio, styleWPrio)) {
            styleW = "auto"
            styleWPrio = prio
          }
          if (prioGe(prio, styleHPrio)) {
            styleH = "auto"
            styleHPrio = prio
          }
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
          styleWPrio = prio
        }
      } else if (prioGe(prio, styleHPrio)) {
        styleH = parsedVal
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
  // Exact Unicode 16.0.0 DerivedBidiClass (R/AL and L)
  const rtlStrongRe = new RegExp(
    "[" +
      "\\u05be\\u05c0\\u05c3\\u05c6\\u05d0-\\u05ea\\u05ef-\\u05f4\\u0608\\u060b\\u060d\\u061b-\\u064a" +
      "\\u066d-\\u066f\\u0671-\\u06d5\\u06e5\\u06e6\\u06ee\\u06ef\\u06fa-\\u070d\\u070f\\u0710\\u0712-\\u072f" +
      "\\u074d-\\u07a5\\u07b1\\u07c0-\\u07ea\\u07f4\\u07f5\\u07fa\\u07fe-\\u0815\\u081a\\u0824\\u0828" +
      "\\u0830-\\u083e\\u0840-\\u0858\\u085e\\u0860-\\u086a\\u0870-\\u088e\\u08a0-\\u08c9\\u200f\\ufb1d" +
      "\\ufb1f-\\ufb28\\ufb2a-\\ufb36\\ufb38-\\ufb3c\\ufb3e\\ufb40\\ufb41\\ufb43\\ufb44\\ufb46-\\ufbc2" +
      "\\ufbd3-\\ufd3d\\ufd50-\\ufd8f\\ufd92-\\ufdc7\\ufdf0-\\ufdfc\\ufe70-\\ufe74\\ufe76-\\ufefc" +
      "\\u{10800}-\\u{10805}\\u{10808}\\u{1080a}-\\u{10835}\\u{10837}\\u{10838}\\u{1083c}\\u{1083f}-\\u{10855}" +
      "\\u{10857}-\\u{1089e}\\u{108a7}-\\u{108af}\\u{108e0}-\\u{108f2}\\u{108f4}\\u{108f5}\\u{108fb}-\\u{1091b}" +
      "\\u{10920}-\\u{10939}\\u{1093f}\\u{10980}-\\u{109b7}\\u{109bc}-\\u{109cf}\\u{109d2}-\\u{10a00}" +
      "\\u{10a10}-\\u{10a13}\\u{10a15}-\\u{10a17}\\u{10a19}-\\u{10a35}\\u{10a40}-\\u{10a48}\\u{10a50}-\\u{10a58}" +
      "\\u{10a60}-\\u{10a9f}\\u{10ac0}-\\u{10ae4}\\u{10aeb}-\\u{10af6}\\u{10b00}-\\u{10b35}\\u{10b40}-\\u{10b55}" +
      "\\u{10b58}-\\u{10b72}\\u{10b78}-\\u{10b91}\\u{10b99}-\\u{10b9c}\\u{10ba9}-\\u{10baf}\\u{10c00}-\\u{10c48}" +
      "\\u{10c80}-\\u{10cb2}\\u{10cc0}-\\u{10cf2}\\u{10cfa}-\\u{10d23}\\u{10d4a}-\\u{10d65}\\u{10d6f}-\\u{10d85}" +
      "\\u{10d8e}\\u{10d8f}\\u{10e80}-\\u{10ea9}\\u{10ead}\\u{10eb0}\\u{10eb1}\\u{10ec2}-\\u{10ec4}" +
      "\\u{10f00}-\\u{10f27}\\u{10f30}-\\u{10f45}\\u{10f51}-\\u{10f59}\\u{10f70}-\\u{10f81}\\u{10f86}-\\u{10f89}" +
      "\\u{10fb0}-\\u{10fcb}\\u{10fe0}-\\u{10ff6}\\u{1e800}-\\u{1e8c4}\\u{1e8c7}-\\u{1e8cf}\\u{1e900}-\\u{1e943}" +
      "\\u{1e94b}\\u{1e950}-\\u{1e959}\\u{1e95e}\\u{1e95f}\\u{1ec71}-\\u{1ecb4}\\u{1ed01}-\\u{1ed3d}" +
      "\\u{1ee00}-\\u{1ee03}\\u{1ee05}-\\u{1ee1f}\\u{1ee21}\\u{1ee22}\\u{1ee24}\\u{1ee27}\\u{1ee29}-\\u{1ee32}" +
      "\\u{1ee34}-\\u{1ee37}\\u{1ee39}\\u{1ee3b}\\u{1ee42}\\u{1ee47}\\u{1ee49}\\u{1ee4b}\\u{1ee4d}-\\u{1ee4f}" +
      "\\u{1ee51}\\u{1ee52}\\u{1ee54}\\u{1ee57}\\u{1ee59}\\u{1ee5b}\\u{1ee5d}\\u{1ee5f}\\u{1ee61}\\u{1ee62}" +
      "\\u{1ee64}\\u{1ee67}-\\u{1ee6a}\\u{1ee6c}-\\u{1ee72}\\u{1ee74}-\\u{1ee77}\\u{1ee79}-\\u{1ee7c}" +
      "\\u{1ee7e}\\u{1ee80}-\\u{1ee89}\\u{1ee8b}-\\u{1ee9b}\\u{1eea1}-\\u{1eea3}\\u{1eea5}-\\u{1eea9}" +
      "\\u{1eeab}-\\u{1eebb}]",
    "u"
  )
  const bidiUnassignedRe = /\p{Cn}/u
  const bidiDefIgnOrNonCharRe = /[\p{Default_Ignorable_Code_Point}\p{Noncharacter_Code_Point}]/u
  const bidiMissingRtlRe =
    /[\u0590-\u08ff\ufb1d-\ufdcf\ufdf0-\ufdff\ufe70-\ufeff\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u
  const bidiMissingEtRe = /[\u20a0-\u20cf]/u
  const ltrBaseRe = /[\p{L}\p{Nl}\p{Mc}]/u
  const ltrExtraRe = new RegExp(
    "[" +
      "\\u0482\\u055a-\\u055f\\u0589\\u0964-\\u0970\\u09e6-\\u09ef\\u09f4-\\u09fa\\u09fd\\u0a66-\\u0a6f" +
      "\\u0a76\\u0ae6-\\u0af0\\u0b66-\\u0b70\\u0b72-\\u0b77\\u0be6-\\u0bf2\\u0c66-\\u0c6f\\u0c77\\u0c7f" +
      "\\u0c84\\u0cbf\\u0cc6\\u0ce6-\\u0cef\\u0d4f\\u0d58-\\u0d5e\\u0d66-\\u0d79\\u0de6-\\u0def\\u0df4" +
      "\\u0e4f-\\u0e5b\\u0ed0-\\u0ed9\\u0f01-\\u0f17\\u0f1a-\\u0f34\\u0f36\\u0f38\\u0f85\\u0fbe-\\u0fc5" +
      "\\u0fc7-\\u0fcc\\u0fce-\\u0fda\\u1040-\\u104f\\u1090-\\u1099\\u109e\\u109f\\u10fb\\u1360-\\u137c" +
      "\\u166d\\u166e\\u16eb-\\u16ed\\u1735\\u1736\\u17d4-\\u17d6\\u17d8-\\u17da\\u17e0-\\u17e9" +
      "\\u1810-\\u1819\\u1946-\\u194f\\u19d0-\\u19da\\u1a1e\\u1a1f\\u1a80-\\u1a89\\u1a90-\\u1a99" +
      "\\u1aa0-\\u1aa6\\u1aa8-\\u1aad\\u1acf-\\u1add\\u1ae0-\\u1aeb\\u1b4e-\\u1b6a\\u1b74-\\u1b7f" +
      "\\u1bb0-\\u1bb9\\u1bfc-\\u1bff\\u1c3b-\\u1c49\\u1c50-\\u1c59\\u1c7e\\u1c7f\\u1cc0-\\u1cc7\\u1cd3" +
      "\\u200e\\u214f\\u2336-\\u237a\\u2395\\u249c-\\u24e9\\u26ac\\u2800-\\u28ff\\u2b96\\u2d70" +
      "\\u3190-\\u319f\\u3200-\\u321c\\u3220-\\u324f\\u3260-\\u327b\\u327f-\\u32b0\\u32c0-\\u32cb" +
      "\\u32d0-\\u3376\\u337b-\\u33dd\\u33e0-\\u33fe\\ua4fe\\ua4ff\\ua620-\\ua629\\ua6f2-\\ua6f7" +
      "\\ua789\\ua78a\\ua830-\\ua837\\ua8ce-\\ua8d9\\ua8f8-\\ua8fa\\ua8fc\\ua900-\\ua909\\ua92e\\ua92f" +
      "\\ua95f\\ua9c1-\\ua9cd\\ua9d0-\\ua9d9\\ua9de\\ua9df\\ua9f0-\\ua9f9\\uaa50-\\uaa59\\uaa5c-\\uaa5f" +
      "\\uaa77-\\uaa79\\uaade\\uaadf\\uaaf0\\uaaf1\\uab5b\\uabeb\\uabf0-\\uabf9\\ue000-\\uf8ff" +
      "\\u{10100}\\u{10102}\\u{10107}-\\u{10133}\\u{10137}-\\u{1013f}\\u{1018d}\\u{1018e}" +
      "\\u{101d0}-\\u{101fc}\\u{10320}-\\u{10323}\\u{1039f}\\u{103d0}\\u{104a0}-\\u{104a9}\\u{1056f}" +
      "\\u{11047}-\\u{1104d}\\u{11066}-\\u{1106f}\\u{110bb}-\\u{110c1}\\u{110cd}\\u{110f0}-\\u{110f9}" +
      "\\u{11136}-\\u{11143}\\u{11174}\\u{11175}\\u{111c5}-\\u{111c8}\\u{111cd}\\u{111d0}-\\u{111d9}" +
      "\\u{111db}\\u{111dd}-\\u{111df}\\u{111e1}-\\u{111f4}\\u{11238}-\\u{1123d}\\u{112a9}" +
      "\\u{112f0}-\\u{112f9}\\u{113d4}\\u{113d5}\\u{113d7}\\u{113d8}\\u{1144b}-\\u{1145b}\\u{1145d}" +
      "\\u{114c6}\\u{114d0}-\\u{114d9}\\u{115c1}-\\u{115d7}\\u{11641}-\\u{11643}\\u{11650}-\\u{11659}" +
      "\\u{116b9}\\u{116c0}-\\u{116c9}\\u{116d0}-\\u{116e3}\\u{11730}-\\u{1173f}\\u{1183b}" +
      "\\u{118e0}-\\u{118f2}\\u{11944}-\\u{11946}\\u{11950}-\\u{11959}\\u{119e2}\\u{11a07}\\u{11a08}" +
      "\\u{11a3f}-\\u{11a46}\\u{11a9a}-\\u{11a9c}\\u{11a9e}-\\u{11aa2}\\u{11b00}-\\u{11b09}\\u{11b60}" +
      "\\u{11b62}-\\u{11b64}\\u{11b66}\\u{11be1}\\u{11bf0}-\\u{11bf9}\\u{11c3f}\\u{11c41}-\\u{11c45}" +
      "\\u{11c50}-\\u{11c6c}\\u{11c70}\\u{11c71}\\u{11d50}-\\u{11d59}\\u{11da0}-\\u{11da9}" +
      "\\u{11de0}-\\u{11de9}\\u{11ef7}\\u{11ef8}\\u{11f43}-\\u{11f59}\\u{11fc0}-\\u{11fd4}\\u{11fff}" +
      "\\u{12470}-\\u{12474}\\u{12ff1}\\u{12ff2}\\u{13430}-\\u{1343f}\\u{16130}-\\u{16139}" +
      "\\u{16a60}-\\u{16a69}\\u{16a6e}\\u{16a6f}\\u{16ac0}-\\u{16ac9}\\u{16af5}\\u{16b37}-\\u{16b3f}" +
      "\\u{16b44}\\u{16b45}\\u{16b50}-\\u{16b59}\\u{16b5b}-\\u{16b61}\\u{16d6d}-\\u{16d79}" +
      "\\u{16e80}-\\u{16e9a}\\u{1bc9c}\\u{1bc9f}\\u{1ccd6}-\\u{1ccef}\\u{1ccfa}-\\u{1ccfc}" +
      "\\u{1ceba}-\\u{1ced0}\\u{1cee0}-\\u{1cef0}\\u{1cf50}-\\u{1cfc3}\\u{1d000}-\\u{1d0f5}" +
      "\\u{1d100}-\\u{1d126}\\u{1d129}-\\u{1d164}\\u{1d16a}-\\u{1d16c}\\u{1d183}\\u{1d184}" +
      "\\u{1d18c}-\\u{1d1a9}\\u{1d1ae}-\\u{1d1e8}\\u{1d2c0}-\\u{1d2d3}\\u{1d2e0}-\\u{1d2f3}" +
      "\\u{1d360}-\\u{1d378}\\u{1d800}-\\u{1d9ff}\\u{1da37}-\\u{1da3a}\\u{1da6d}-\\u{1da74}" +
      "\\u{1da76}-\\u{1da83}\\u{1da85}-\\u{1da8b}\\u{1e140}-\\u{1e149}\\u{1e14f}\\u{1e2f0}-\\u{1e2f9}" +
      "\\u{1e4f0}-\\u{1e4f9}\\u{1e5f1}-\\u{1e5fa}\\u{1e5ff}\\u{1e6e3}\\u{1e6e6}\\u{1e6ee}\\u{1e6ef}" +
      "\\u{1e6f5}\\u{1f110}-\\u{1f12e}\\u{1f130}-\\u{1f169}\\u{1f170}-\\u{1f1ac}\\u{1f1e6}-\\u{1f202}" +
      "\\u{1f210}-\\u{1f23b}\\u{1f240}-\\u{1f248}\\u{1f250}\\u{1f251}\\u{1f6d8}\\u{1f777}-\\u{1f77a}" +
      "\\u{1f8d0}-\\u{1f8d8}\\u{1fa54}-\\u{1fa57}\\u{1fa8a}\\u{1fa8e}\\u{1fac8}\\u{1facd}\\u{1faea}" +
      "\\u{1faef}\\u{1fbfa}\\u{f0000}-\\u{ffffd}\\u{100000}-\\u{10fffd}]",
    "u"
  )
  const ltrExcludeRe = new RegExp(
    "[" +
      "\\u02b9\\u02ba\\u02c6-\\u02cf\\u02ec\\u0374\\u2e2f\\ua67f\\ua717-\\ua71f\\ua788" +
      "\\u{10140}-\\u{10174}]",
    "u"
  )
  const findFirstStrongDir = (text: string): "ltr" | "rtl" | undefined => {
    for (const ch of text) {
      if (bidiUnassignedRe.test(ch) && !bidiDefIgnOrNonCharRe.test(ch)) {
        if (bidiMissingRtlRe.test(ch)) return "rtl"
        if (!bidiMissingEtRe.test(ch)) return "ltr"
        continue
      }
      if (rtlStrongRe.test(ch)) return "rtl"
      if ((ltrBaseRe.test(ch) && !ltrExcludeRe.test(ch)) || ltrExtraRe.test(ch)) return "ltr"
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
