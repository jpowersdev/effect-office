/**
 * PDF functions: sampled, exponential, stitching and PostScript calculator.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import { isArray, isDict, isStream, type PdfDict, type PdfValue } from "../pdfObjects.ts"
import type { Loader } from "../pdfText.ts"
import { bytesToBinaryString } from "../text.ts"
import { clamp } from "./geometry.ts"

export type PdfFunction = (inputs: ReadonlyArray<number>) => ReadonlyArray<number>

const interpolate = (x: number, x0: number, x1: number, y0: number, y1: number): number =>
  x1 === x0 ? y0 : y0 + (x - x0) * (y1 - y0) / (x1 - x0)

export const numbersIn = (loader: Loader, value: PdfValue | undefined): ReadonlyArray<number> => {
  const array = loader.resolve(value)
  return isArray(array)
    ? Arr.flatMap(array.items, (item) => {
      const number = loader.resolve(item)
      return typeof number === "number" ? [number] : []
    })
    : []
}

const sampled = (
  loader: Loader,
  dict: PdfDict,
  data: Uint8Array,
  domain: ReadonlyArray<number>,
  range: ReadonlyArray<number>
): PdfFunction | undefined => {
  const size = numbersIn(loader, dict.entries.get("Size"))
  const bitsValue = loader.resolve(dict.entries.get("BitsPerSample"))
  const bits = typeof bitsValue === "number" ? bitsValue : 8
  const inputs = domain.length >> 1
  const outputs = range.length >> 1
  if (size.length < inputs || outputs === 0 || inputs > 8 || Arr.some(size, (n) => n < 1)) return undefined
  const encodeGiven = numbersIn(loader, dict.entries.get("Encode"))
  const encode = encodeGiven.length >= inputs * 2 ? encodeGiven : Arr.flatMap(size, (n) => [0, n - 1])
  const decodeGiven = numbersIn(loader, dict.entries.get("Decode"))
  const decode = decodeGiven.length >= outputs * 2 ? decodeGiven : range
  const max = 2 ** bits - 1
  const sample = (index: number): number => {
    let bit = index * bits
    let value = 0
    for (let left = bits; left > 0;) {
      const take = Math.min(left, 8 - (bit & 7))
      const byte = data[bit >> 3] ?? 0
      value = value * 2 ** take + ((byte >> (8 - (bit & 7) - take)) & ((1 << take) - 1))
      bit += take
      left -= take
    }
    return value
  }
  return (values) => {
    const floors: Array<number> = []
    const parts: Array<number> = []
    for (let i = 0; i < inputs; i++) {
      const x = clamp(values[i] ?? 0, domain[i * 2]!, domain[i * 2 + 1]!)
      const e = clamp(
        interpolate(x, domain[i * 2]!, domain[i * 2 + 1]!, encode[i * 2]!, encode[i * 2 + 1]!),
        0,
        size[i]! - 1
      )
      const floor = clamp(Math.floor(e), 0, Math.max(0, size[i]! - 2))
      floors.push(floor)
      parts.push(e - floor)
    }
    const totals = Arr.makeBy(outputs, () => 0)
    for (let corner = 0; corner < 1 << inputs; corner++) {
      let weight = 1
      let index = 0
      let stride = 1
      for (let i = 0; i < inputs; i++) {
        const upper = (corner >> i) & 1
        weight *= upper === 1 ? parts[i]! : 1 - parts[i]!
        index += Math.min(size[i]! - 1, floors[i]! + upper) * stride
        stride *= size[i]!
      }
      if (weight === 0) continue
      for (let j = 0; j < outputs; j++) totals[j] = totals[j]! + weight * sample(index * outputs + j)
    }
    return Arr.map(
      totals,
      (total, j) =>
        clamp(interpolate(total, 0, max, decode[j * 2]!, decode[j * 2 + 1]!), range[j * 2]!, range[j * 2 + 1]!)
    )
  }
}

// -- PostScript calculator ----------------------------------------------------------

type Instruction = number | string | ReadonlyArray<Instruction>

const parseCalculator = (text: string): ReadonlyArray<Instruction> | undefined => {
  const tokens = Arr.filter(Str.split(/\s+|(?=[{}])|(?<=[{}])/)(Str.replace(/%[^\r\n]*/g, " ")(text)), Str.isNonEmpty)
  let at = 0
  const block = (depth: number): ReadonlyArray<Instruction> | undefined => {
    if (tokens[at++] !== "{" || depth > 32) return undefined
    const out: Array<Instruction> = []
    while (at < tokens.length) {
      const token = tokens[at]!
      if (token === "}") {
        at++
        return out
      }
      if (token === "{") {
        const inner = block(depth + 1)
        if (inner === undefined) return undefined
        out.push(inner)
        continue
      }
      at++
      out.push(Option.getOrElse(Num.parse(token), () => token))
    }
    return out
  }
  return block(0)
}

const runCalculator = (program: ReadonlyArray<Instruction>, stack: Array<number>): void => {
  const pop = (): number => stack.pop() ?? 0
  const degrees = 180 / Math.PI
  for (let i = 0; i < program.length; i++) {
    const step = program[i]!
    if (typeof step === "number") {
      stack.push(step)
      continue
    }
    if (typeof step !== "string") {
      const next = program[i + 1]
      if (next === "if") {
        if (pop() !== 0) runCalculator(step, stack)
        i++
      } else if (typeof next === "object" && program[i + 2] === "ifelse") {
        runCalculator(pop() !== 0 ? step : next, stack)
        i += 2
      }
      continue
    }
    switch (step) {
      case "abs":
        stack.push(Math.abs(pop()))
        break
      case "add":
        stack.push(pop() + pop())
        break
      case "and":
        stack.push(pop() & pop())
        break
      case "atan": {
        const den = pop()
        const angle = Math.atan2(pop(), den) * degrees
        stack.push(angle < 0 ? angle + 360 : angle)
        break
      }
      case "bitshift": {
        const shift = pop()
        const value = pop()
        stack.push(shift >= 0 ? value << shift : value >> -shift)
        break
      }
      case "ceiling":
        stack.push(Math.ceil(pop()))
        break
      case "copy": {
        const count = pop()
        if (count > 0 && count <= stack.length && stack.length < 1000) stack.push(...stack.slice(-count))
        break
      }
      case "cos":
        stack.push(Math.cos(pop() / degrees))
        break
      case "cvi":
      case "truncate":
        stack.push(Math.trunc(pop()))
        break
      case "cvr":
        break
      case "div": {
        const b = pop()
        const a = pop()
        stack.push(Option.getOrElse(Num.divide(a, b), () => 0))
        break
      }
      case "dup": {
        const a = pop()
        stack.push(a, a)
        break
      }
      case "eq":
        stack.push(pop() === pop() ? 1 : 0)
        break
      case "exch": {
        const b = pop()
        const a = pop()
        stack.push(b, a)
        break
      }
      case "exp": {
        const power = pop()
        const value = pop() ** power
        stack.push(Number.isFinite(value) ? value : 0)
        break
      }
      case "false":
        stack.push(0)
        break
      case "floor":
        stack.push(Math.floor(pop()))
        break
      case "ge":
        stack.push(pop() <= pop() ? 1 : 0)
        break
      case "gt":
        stack.push(pop() < pop() ? 1 : 0)
        break
      case "idiv": {
        const b = pop()
        const a = pop()
        stack.push(b === 0 ? 0 : Math.trunc(a / b))
        break
      }
      case "index": {
        const from = pop()
        stack.push(stack[stack.length - 1 - from] ?? 0)
        break
      }
      case "le":
        stack.push(pop() >= pop() ? 1 : 0)
        break
      case "ln":
        stack.push(Math.log(Math.max(Number.MIN_VALUE, pop())))
        break
      case "log":
        stack.push(Math.log10(Math.max(Number.MIN_VALUE, pop())))
        break
      case "lt":
        stack.push(pop() > pop() ? 1 : 0)
        break
      case "mod": {
        const b = pop()
        const a = pop()
        stack.push(b === 0 ? 0 : a % b)
        break
      }
      case "mul":
        stack.push(pop() * pop())
        break
      case "ne":
        stack.push(pop() !== pop() ? 1 : 0)
        break
      case "neg":
        stack.push(-pop())
        break
      case "not": {
        const a = pop()
        stack.push(a === 0 ? 1 : a === 1 ? 0 : ~a)
        break
      }
      case "or":
        stack.push(pop() | pop())
        break
      case "pop":
        pop()
        break
      case "roll": {
        const by = pop()
        const size = pop()
        if (size > 0 && size <= stack.length) {
          const top = stack.splice(stack.length - size, size)
          for (let k = 0; k < size; k++) stack.push(top[(((k - by) % size) + size) % size]!)
        }
        break
      }
      case "round":
        stack.push(Math.round(pop()))
        break
      case "sin":
        stack.push(Math.sin(pop() / degrees))
        break
      case "sqrt":
        stack.push(Math.sqrt(Math.max(0, pop())))
        break
      case "sub": {
        const b = pop()
        stack.push(pop() - b)
        break
      }
      case "true":
        stack.push(1)
        break
      case "xor":
        stack.push(pop() ^ pop())
        break
    }
  }
}

/** Reads a function, or `undefined` when it is not one that can be run. */
export const readFunction = (
  loader: Loader,
  value: PdfValue | undefined,
  depth = 0
): Effect.Effect<PdfFunction | undefined, OfficeError> =>
  Effect.gen(function*() {
    const resolved = loader.resolve(value)
    const dict = isStream(resolved) ? resolved.dict : isDict(resolved) ? resolved : undefined
    if (dict === undefined || depth > 8) return undefined
    const type = loader.resolve(dict.entries.get("FunctionType"))
    const domain = numbersIn(loader, dict.entries.get("Domain"))
    const range = numbersIn(loader, dict.entries.get("Range"))
    if (domain.length < 2) return undefined
    const limit = (values: ReadonlyArray<number>): ReadonlyArray<number> =>
      range.length < values.length * 2
        ? values
        : Arr.map(values, (v, i) => clamp(v, range[i * 2]!, range[i * 2 + 1]!))

    if (type === 0 && isStream(resolved)) {
      const data = yield* loader.decode(resolved)
      return sampled(loader, dict, data, domain, range)
    }
    if (type === 2) {
      const from = numbersIn(loader, dict.entries.get("C0"))
      const to = numbersIn(loader, dict.entries.get("C1"))
      const c0 = from.length === 0 ? [0] : from
      const c1 = to.length === 0 ? [1] : to
      const exponent = loader.resolve(dict.entries.get("N"))
      const n = typeof exponent === "number" ? exponent : 1
      return ([x = 0]) => {
        const t = clamp(x, domain[0]!, domain[1]!) ** n
        return limit(Arr.map(c0, (c, i) => c + (Number.isFinite(t) ? t : 0) * ((c1[i] ?? 0) - c)))
      }
    }
    if (type === 3) {
      const list = loader.resolve(dict.entries.get("Functions"))
      const bounds = numbersIn(loader, dict.entries.get("Bounds"))
      const encode = numbersIn(loader, dict.entries.get("Encode"))
      const functions: Array<PdfFunction> = []
      for (const item of isArray(list) ? list.items : []) {
        const part = yield* readFunction(loader, item, depth + 1)
        if (part === undefined) return undefined
        functions.push(part)
      }
      if (functions.length === 0 || bounds.length < functions.length - 1) return undefined
      return ([input = 0]) => {
        const x = clamp(input, domain[0]!, domain[1]!)
        let k = 0
        while (k < functions.length - 1 && x >= bounds[k]!) k++
        const low = k === 0 ? domain[0]! : bounds[k - 1]!
        const high = k === functions.length - 1 ? domain[1]! : bounds[k]!
        return limit(functions[k]!([interpolate(x, low, high, encode[k * 2] ?? 0, encode[k * 2 + 1] ?? 1)]))
      }
    }
    if (type === 4 && isStream(resolved)) {
      const data = yield* loader.decode(resolved)
      const program = parseCalculator(bytesToBinaryString(data))
      if (program === undefined || range.length < 2) return undefined
      const outputs = range.length >> 1
      return (values) => {
        const stack: Array<number> = []
        for (let i = 0; i < domain.length >> 1; i++) {
          stack.push(clamp(values[i] ?? 0, domain[i * 2]!, domain[i * 2 + 1]!))
        }
        runCalculator(program, stack)
        const results = stack.slice(-outputs)
        while (results.length < outputs) results.unshift(0)
        return limit(results)
      }
    }
    return undefined
  })

/** A function with several outputs, given as one or as a list with one output each. */
export const readFunctions = (
  loader: Loader,
  value: PdfValue | undefined
): Effect.Effect<PdfFunction | undefined, OfficeError> =>
  Effect.gen(function*() {
    const resolved = loader.resolve(value)
    if (!isArray(resolved)) return yield* readFunction(loader, resolved)
    const functions: Array<PdfFunction> = []
    for (const item of resolved.items) {
      const part = yield* readFunction(loader, item)
      if (part === undefined) return undefined
      functions.push(part)
    }
    return (inputs) => Arr.map(functions, (f) => f(inputs)[0] ?? 0)
  })
