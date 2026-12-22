/**
 * Renders values with Excel number formats, as Excel shows them in the en-US locale.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"

/** The formats Excel keeps by id rather than writing them into the file (en-US). */
export const builtInFormatCodes: Readonly<Record<number, string>> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: "\"$\"#,##0_);\\(\"$\"#,##0\\)",
  6: "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)",
  7: "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)",
  8: "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "m/d/yyyy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yyyy h:mm",
  37: "#,##0_);\\(#,##0\\)",
  38: "#,##0_);[Red]\\(#,##0\\)",
  39: "#,##0.00_);\\(#,##0.00\\)",
  40: "#,##0.00_);[Red]\\(#,##0.00\\)",
  41: "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
  42: "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
  43: "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)",
  44: "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mmss.0",
  48: "##0.0E+0",
  49: "@"
}

// -- Tokens ------------------------------------------------------------------------

type Token =
  | { readonly _tag: "Literal"; readonly text: string }
  | { readonly _tag: "Digit"; readonly char: "0" | "#" | "?" }
  | { readonly _tag: "Point" }
  | { readonly _tag: "Comma" }
  | { readonly _tag: "Percent" }
  | { readonly _tag: "Exponent"; readonly sign: "+" | "-" }
  | { readonly _tag: "Slash" }
  | { readonly _tag: "Text" }
  | { readonly _tag: "Date"; readonly field: string }
  | { readonly _tag: "Elapsed"; readonly unit: "h" | "m" | "s"; readonly width: number }
  | { readonly _tag: "AmPm"; readonly upper: boolean; readonly short: boolean }
  | { readonly _tag: "General" }

interface Section {
  readonly tokens: ReadonlyArray<Token>
  readonly condition?: { readonly op: string; readonly value: number } | undefined
  readonly isDate: boolean
}

const literal = (text: string): Token => ({ _tag: "Literal", text })

const tokenize = (code: string): Section => {
  const tokens: Array<Token> = []
  let condition: Section["condition"]
  let i = 0
  const lower = Str.toLowerCase(code)
  while (i < code.length) {
    const c = code[i]!
    const rest = Str.slice(i)(lower)
    if (c === "\"") {
      const end = indexFrom(code, "\"", i + 1)
      tokens.push(literal(Str.slice(i + 1, end === -1 ? code.length : end)(code)))
      i = end === -1 ? code.length : end + 1
    } else if (c === "\\" || c === "!") {
      tokens.push(literal(code[i + 1] ?? ""))
      i += 2
    } else if (c === "_") {
      // Space as wide as the next character
      tokens.push(literal(" "))
      i += 2
    } else if (c === "*") {
      // Repeat the next character to fill the cell: nothing without a cell width
      i += 2
    } else if (c === "[") {
      const end = indexFrom(code, "]", i)
      const inside = Str.slice(i + 1, end === -1 ? code.length : end)(code)
      i = end === -1 ? code.length : end + 1
      const elapsed = /^(h+|m+|s+)$/i.exec(inside)
      const cond = /^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$/.exec(inside)
      const currency = /^\$([^-\]]*)/.exec(inside)
      if (elapsed !== null) {
        const unit = Str.toLowerCase(elapsed[1]![0]!) as "h" | "m" | "s"
        tokens.push({ _tag: "Elapsed", unit, width: elapsed[1]!.length })
      } else if (cond !== null) {
        condition = { op: cond[1]!, value: Number(cond[2]) }
      } else if (currency !== null) {
        if (currency[1]!.length > 0) tokens.push(literal(currency[1]!))
      }
      // Colours ([Red], [Color10]) and other bracketed codes show nothing
    } else if (Str.startsWith("general")(rest)) {
      tokens.push({ _tag: "General" })
      i += 7
    } else if (Str.startsWith("am/pm")(rest)) {
      tokens.push({ _tag: "AmPm", upper: c === "A", short: false })
      i += 5
    } else if (Str.startsWith("a/p")(rest)) {
      tokens.push({ _tag: "AmPm", upper: c === "A", short: true })
      i += 3
    } else if ((c === "E" || c === "e") && (code[i + 1] === "+" || code[i + 1] === "-")) {
      tokens.push({ _tag: "Exponent", sign: code[i + 1] as "+" | "-" })
      i += 2
    } else if (Str.includes(Str.toLowerCase(c))("ymdhse")) {
      let j = i
      while (j < code.length && Str.toLowerCase(code[j]!) === Str.toLowerCase(c)) j++
      tokens.push({ _tag: "Date", field: Str.slice(i, j)(lower) })
      i = j
    } else if (c === "0" || c === "#" || c === "?") {
      tokens.push({ _tag: "Digit", char: c })
      i++
    } else if (c === ".") {
      // Fractional seconds follow seconds
      const previous = Option.getOrUndefined(Arr.findLast(tokens, (t) => t._tag !== "Literal"))
      if (previous?._tag === "Date" && previous.field[0] === "s" && code[i + 1] === "0") {
        let j = i + 1
        while (code[j] === "0") j++
        tokens.push({ _tag: "Date", field: Str.slice(i, j)(code) })
        i = j
      } else {
        tokens.push({ _tag: "Point" })
        i++
      }
    } else if (c === ",") {
      tokens.push({ _tag: "Comma" })
      i++
    } else if (c === "%") {
      tokens.push({ _tag: "Percent" })
      i++
    } else if (c === "/") {
      tokens.push({ _tag: "Slash" })
      i++
    } else if (c === "@") {
      tokens.push({ _tag: "Text" })
      i++
    } else {
      tokens.push(literal(c))
      i++
    }
  }
  const isDate = Arr.some(tokens, (t) => t._tag === "Date" || t._tag === "Elapsed" || t._tag === "AmPm")
  // m after an hour or before a second is minutes; otherwise it is a month
  const fields: Array<Token> = []
  for (const [index, token] of tokens.entries()) {
    if (token._tag === "Date" && token.field[0] === "m" && token.field.length <= 2) {
      const before = Option.getOrUndefined(
        Arr.findLast(Arr.take(tokens, index), (t) => t._tag === "Date" || t._tag === "Elapsed")
      )
      const after = Arr.findFirst(Arr.drop(tokens, index + 1), (t) => t._tag === "Date" || t._tag === "Elapsed")
      const isMinute = (before !== undefined &&
        ((before._tag === "Date" && before.field[0] === "h") || (before._tag === "Elapsed" && before.unit === "h"))) ||
        (after._tag === "Some" &&
          ((after.value._tag === "Date" && after.value.field[0] === "s") ||
            (after.value._tag === "Elapsed" && after.value.unit === "s")))
      fields.push(isMinute ? { _tag: "Date", field: token.field === "m" ? "n" : "nn" } : token)
    } else {
      fields.push(token)
    }
  }
  return { tokens: fields, condition, isDate }
}

/** Splits a format into its sections at semicolons outside quotes, escapes and brackets. */
const splitSections = (code: string): ReadonlyArray<string> => {
  const sections: Array<string> = []
  let current = ""
  for (let i = 0; i < code.length; i++) {
    const c = code[i]!
    if (c === "\"") {
      const end = indexFrom(code, "\"", i + 1)
      const stop = end === -1 ? code.length - 1 : end
      current += Str.slice(i, stop + 1)(code)
      i = stop
    } else if (c === "\\" || c === "_" || c === "*") {
      current += Str.slice(i, i + 2)(code)
      i++
    } else if (c === "[") {
      const end = indexFrom(code, "]", i)
      const stop = end === -1 ? code.length - 1 : end
      current += Str.slice(i, stop + 1)(code)
      i = stop
    } else if (c === ";") {
      sections.push(current)
      current = ""
    } else {
      current += c
    }
  }
  sections.push(current)
  return sections
}

const cache = new Map<string, ReadonlyArray<Section>>()

const parse = (code: string): ReadonlyArray<Section> => {
  const cached = cache.get(code)
  if (cached !== undefined) return cached
  const sections = Arr.map(splitSections(code), tokenize)
  if (cache.size > 1000) cache.clear()
  cache.set(code, sections)
  return sections
}

// -- General -----------------------------------------------------------------------

/** Excel's General format: up to eleven characters, switching to scientific notation for very large or small numbers. */
export const formatGeneral = (value: number): string => {
  if (value === 0) return "0"
  const abs = Math.abs(value)
  if (abs >= 1e11 || abs < 1e-9) {
    const [mantissa, exponent] = Str.split("e")(value.toExponential(5))
    const trimmed = Str.replace(/\.?0+$/, "")(mantissa!)
    const power = Number(exponent)
    return `${trimmed}E${power < 0 ? "-" : "+"}${Str.padStart(2, "0")(String(Math.abs(power)))}`
  }
  for (let precision = 11; precision > 0; precision--) {
    const text = String(Number(value.toPrecision(precision)))
    if (!Str.includes("e")(text) && text.length <= (value < 0 ? 12 : 11)) return text
  }
  return String(value)
}

// -- Numbers -----------------------------------------------------------------------

const groupThousands = (digits: string): string => Str.replace(/\B(?=(\d{3})+(?!\d))/g, ",")(digits)

/** Fills digit placeholders right to left; digits left over go before the first placeholder. */
const fillInteger = (tokens: ReadonlyArray<Token>, digits: string, grouping: boolean): string => {
  const placeholders = Arr.filter(tokens, (t) => t._tag === "Digit") as ReadonlyArray<{ readonly char: string }>
  if (grouping) {
    const zeros = Arr.filter(placeholders, (p) => p.char === "0").length
    const padded = Str.padStart(zeros, "0")(digits)
    const text = padded.length === 0 ? "" : groupThousands(padded)
    let placed = false
    return Arr.join(
      Arr.map(tokens, (t) => {
        if (t._tag === "Literal") return t.text
        if (t._tag !== "Digit" || placed) return ""
        placed = true
        return text
      }),
      ""
    )
  }
  let remaining = digits
  const out: Array<string> = []
  const firstDigit = Arr.findFirstIndex(tokens, (t) => t._tag === "Digit")
  for (let i = tokens.length - 1; i >= 0; i--) {
    const t = tokens[i]!
    if (t._tag === "Literal") {
      out.unshift(t.text)
    } else if (t._tag === "Digit") {
      const isFirst = firstDigit._tag === "Some" && firstDigit.value === i
      if (remaining.length > 0) {
        out.unshift(isFirst ? remaining : remaining[remaining.length - 1]!)
        remaining = isFirst ? "" : Str.slice(0, -1)(remaining)
      } else {
        out.unshift(t.char === "0" ? "0" : t.char === "?" ? " " : "")
      }
    }
  }
  return Arr.join(out, "")
}

/** Fills decimal placeholders; trailing zeros show for 0, as spaces for ?, and not at all for #. */
const fillDecimals = (tokens: ReadonlyArray<Token>, digits: string): string => {
  const out: Array<string> = []
  let index = Arr.filter(tokens, (t) => t._tag === "Digit").length
  let trailing = true
  for (let i = tokens.length - 1; i >= 0; i--) {
    const t = tokens[i]!
    if (t._tag === "Literal") {
      out.unshift(t.text)
    } else if (t._tag === "Digit") {
      const digit = digits[--index] ?? "0"
      if (trailing && digit === "0" && t.char !== "0") {
        out.unshift(t.char === "?" ? " " : "")
      } else {
        trailing = false
        out.unshift(digit)
      }
    }
  }
  return Arr.join(out, "")
}

const fixed = (value: number, decimals: number): readonly [string, string] => {
  const text = Num.round(value, decimals).toFixed(decimals)
  const [whole, fraction = ""] = Str.split(".")(text)
  return [whole === "0" ? "" : whole!, fraction]
}

/** The fraction closest to `value` with a denominator up to `maxDenominator`. */
const bestFraction = (value: number, maxDenominator: number): readonly [number, number] => {
  let best: readonly [number, number] = [Math.round(value), 1]
  let error = Math.abs(value - best[0])
  for (let d = 2; d <= maxDenominator && error > 0; d++) {
    const n = Math.round(value * d)
    const e = Math.abs(value - n / d)
    if (e < error - 1e-12) {
      best = [n, d]
      error = e
    }
  }
  return best
}

const formatFraction = (tokens: ReadonlyArray<Token>, value: number): string => {
  const slash = Arr.findFirstIndex(tokens, (t) => t._tag === "Slash")
  if (slash._tag === "None") return ""
  const before = Arr.take(tokens, slash.value)
  const after = Arr.drop(tokens, slash.value + 1)
  // The denominator: its placeholders, or a fixed number written after the slash
  const denominatorDigits = Arr.takeWhile(after, (t) => t._tag === "Digit")
  const fixedDenominator = Arr.join(
    Arr.map(
      Arr.takeWhile(after, (t) => t._tag === "Literal" && /^\d$/.test(t.text)),
      (t) => (t as { text: string }).text
    ),
    ""
  )
  const tail = Arr.drop(after, Math.max(denominatorDigits.length, fixedDenominator.length))
  // Numerator placeholders run back from the slash to a literal; anything before is the whole part
  let start = before.length
  while (start > 0 && before[start - 1]!._tag === "Digit") start--
  const numeratorTokens = Arr.drop(before, start)
  const leading = Arr.take(before, start)
  const hasWhole = Arr.some(leading, (t) => t._tag === "Digit")
  const whole = hasWhole ? Math.trunc(value) : 0
  const rest = value - whole
  const [numerator, denominator] = fixedDenominator.length > 0
    ? [Math.round(rest * Number(fixedDenominator)), Number(fixedDenominator)]
    : bestFraction(rest, 10 ** denominatorDigits.length - 1)
  const [w, n] = numerator === denominator && fixedDenominator.length === 0 ? [whole + 1, 0] : [whole, numerator]
  const wholeText = hasWhole ? fillInteger(leading, w === 0 ? "" : String(w), false) : ""
  const literalsTail = Arr.join(Arr.map(tail, (t) => t._tag === "Literal" ? t.text : ""), "")
  if (n === 0 && hasWhole) {
    // No fraction: Excel keeps its width with spaces
    const width = numeratorTokens.length + 1 + Math.max(denominatorDigits.length, fixedDenominator.length)
    return (w === 0 && !Arr.some(leading, (t) => t._tag === "Digit" && t.char === "0") ? "0" : wholeText) +
      Str.repeat(width)(" ") + literalsTail
  }
  const numeratorText = fillInteger(numeratorTokens, String(n), false)
  const denominatorText = fixedDenominator.length > 0
    ? fixedDenominator
    : Str.padEnd(denominatorDigits.length, " ")(String(denominator))
  return `${wholeText}${numeratorText}/${denominatorText}${literalsTail}`
}

const formatNumberSection = (section: Section, value: number): string => {
  const tokens = section.tokens
  if (Arr.some(tokens, (t) => t._tag === "General")) {
    return Arr.join(
      Arr.map(tokens, (t) => t._tag === "Literal" ? t.text : t._tag === "General" ? formatGeneral(value) : ""),
      ""
    )
  }
  const percents = Arr.filter(tokens, (t) => t._tag === "Percent").length
  let scaled = value * 100 ** percents
  if (Arr.some(tokens, (t) => t._tag === "Slash") && Arr.some(tokens, (t) => t._tag === "Digit")) {
    return formatFraction(tokens, scaled)
  }
  const exponentAt = Arr.findFirstIndex(tokens, (t) => t._tag === "Exponent")
  const mantissa = exponentAt._tag === "Some" ? Arr.take(tokens, exponentAt.value) : tokens
  const pointAt = Arr.findFirstIndex(mantissa, (t) => t._tag === "Point")
  const integerTokens = pointAt._tag === "Some" ? Arr.take(mantissa, pointAt.value) : mantissa
  const decimalTokens = pointAt._tag === "Some" ? Arr.drop(mantissa, pointAt.value + 1) : []
  const decimals = Arr.filter(decimalTokens, (t) => t._tag === "Digit").length
  // Commas right after the last integer placeholder divide by 1000; between placeholders they group
  const lastDigit = Arr.findLastIndex(mantissa, (t) => t._tag === "Digit")
  const firstDigit = Arr.findFirstIndex(integerTokens, (t) => t._tag === "Digit")
  let grouping = false
  let scale = 0
  for (const [i, t] of mantissa.entries()) {
    if (t._tag !== "Comma") continue
    if (lastDigit._tag === "Some" && i > lastDigit.value) scale++
    else if (firstDigit._tag === "Some" && i > firstDigit.value && (pointAt._tag === "None" || i < pointAt.value)) {
      grouping = true
    }
  }
  if (pointAt._tag === "None" && scale === 0 && lastDigit._tag === "None") {
    // A section without placeholders shows only its literals
    return Arr.join(Arr.map(tokens, (t) => t._tag === "Literal" ? t.text : t._tag === "Percent" ? "%" : ""), "")
  }
  scaled = scaled / 1000 ** scale
  const visible = (part: ReadonlyArray<Token>) => Arr.filter(part, (t) => t._tag !== "Comma" && t._tag !== "Point")
  const percentText = (part: ReadonlyArray<Token>) => Arr.map(part, (t) => t._tag === "Percent" ? literal("%") : t)
  if (exponentAt._tag === "Some") {
    const exponentToken = tokens[exponentAt.value] as { readonly sign: "+" | "-" }
    const exponentTokens = Arr.drop(tokens, exponentAt.value + 1)
    const integerPlaces = Arr.filter(integerTokens, (t) => t._tag === "Digit").length
    let exponent = scaled === 0 ? 0 : Math.floor(Math.log10(Math.abs(scaled)))
    exponent = Arr.some(integerTokens, (t) => t._tag === "Digit" && t.char === "#") && integerPlaces > 1
      ? Math.floor(exponent / integerPlaces) * integerPlaces
      : exponent - (integerPlaces - 1)
    let m = scaled / 10 ** exponent
    // Rounding can carry the mantissa up a digit
    if (Number(Math.abs(m).toFixed(decimals)) >= 10 ** Math.max(integerPlaces, 1)) {
      exponent += 1
      m = scaled / 10 ** exponent
    }
    const [whole, fraction] = fixed(Math.abs(m), decimals)
    const exponentDigits = Arr.filter(exponentTokens, (t) => t._tag === "Digit").length
    const sign = exponent < 0 ? "-" : exponentToken.sign === "+" ? "+" : ""
    const exponentText = `E${sign}${Str.padStart(exponentDigits, "0")(String(Math.abs(exponent)))}`
    const exponentLiterals = Arr.join(
      Arr.map(Arr.drop(exponentTokens, exponentDigits), (t) => t._tag === "Literal" ? t.text : ""),
      ""
    )
    return fillInteger(visible(percentText(integerTokens)), whole, false) +
      (pointAt._tag === "Some" ? "." + fillDecimals(visible(percentText(decimalTokens)), fraction) : "") +
      exponentText + exponentLiterals
  }
  const [whole, fraction] = fixed(Math.abs(scaled), decimals)
  return fillInteger(visible(percentText(integerTokens)), whole, grouping) +
    (pointAt._tag === "Some" ? "." + fillDecimals(visible(percentText(decimalTokens)), fraction) : "")
}

// -- Dates -------------------------------------------------------------------------

const monthNames = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December"
]
const dayNames = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]

interface DateParts {
  readonly year: number
  readonly month: number
  readonly day: number
  readonly weekday: number
  readonly hours: number
  readonly minutes: number
  readonly seconds: number
  /** The fraction of a second, as a number of `10 ** -fractionDigits`. */
  readonly fraction: number
}

const dateParts = (serial: number, date1904: boolean, fractionDigits: number): DateParts | undefined => {
  if (!Number.isFinite(serial) || serial < 0 || serial > 2958465) return undefined
  let days = Math.floor(serial)
  const unit = 10 ** fractionDigits
  // Round the time to what the format shows
  let ticks = Math.round((serial - days) * 86400 * unit)
  if (ticks >= 86400 * unit) {
    days += 1
    ticks -= 86400 * unit
  }
  const fraction = ticks % unit
  const totalSeconds = Math.floor(ticks / unit)
  const time = {
    hours: Math.floor(totalSeconds / 3600),
    minutes: Math.floor(totalSeconds / 60) % 60,
    seconds: totalSeconds % 60,
    fraction
  }
  if (!date1904 && days === 60) {
    // Excel keeps Lotus 1-2-3's 29 February 1900
    return { year: 1900, month: 2, day: 29, weekday: 3, ...time }
  }
  if (!date1904 && days === 0) return { year: 1900, month: 1, day: 0, weekday: 6, ...time }
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, days < 60 ? 31 : 30)
  const date = DateTime.toPartsUtc(DateTime.makeUnsafe(epoch + days * 86_400_000))
  return {
    year: date.year,
    month: date.month,
    day: date.day,
    weekday: date.weekDay,
    ...time
  }
}

/** The index of `search` at or after `from`, or -1. */
const indexFrom = (text: string, search: string, from: number): number =>
  Option.match(Str.indexOf(search)(Str.slice(from)(text)), { onNone: () => -1, onSome: (index) => index + from })

const pad2 = (n: number) => Str.padStart(2, "0")(String(n))

const formatDateSection = (section: Section, value: number, date1904: boolean): string => {
  const fractionToken = Arr.findFirst(section.tokens, (t) => t._tag === "Date" && t.field[0] === ".")
  const fractionDigits = fractionToken._tag === "Some" ? (fractionToken.value as { field: string }).field.length - 1 : 0
  const parts = dateParts(value, date1904, fractionDigits)
  if (parts === undefined) return Str.repeat(11)("#")
  const twelveHour = Arr.some(section.tokens, (t) => t._tag === "AmPm")
  const hour12 = parts.hours % 12 === 0 ? 12 : parts.hours % 12
  const totalSeconds = Num.round(value * 86400, fractionDigits)
  return Arr.join(
    Arr.map(section.tokens, (t): string => {
      switch (t._tag) {
        case "Literal":
          return t.text
        case "AmPm": {
          const pm = parts.hours >= 12
          const text = t.short ? (pm ? "P" : "A") : pm ? "PM" : "AM"
          return t.upper ? text : Str.toLowerCase(text)
        }
        case "Elapsed": {
          const amount = t.unit === "h" ? totalSeconds / 3600 : t.unit === "m" ? totalSeconds / 60 : totalSeconds
          return Str.padStart(t.width, "0")(String(Math.floor(amount)))
        }
        case "Date": {
          const f = t.field
          switch (f[0]) {
            case "y":
            case "e":
              return f.length <= 2 && f[0] === "y" ? pad2(parts.year % 100) : String(parts.year)
            case "m":
              return f.length === 1
                ? String(parts.month)
                : f.length === 2
                ? pad2(parts.month)
                : f.length === 3
                ? Str.slice(0, 3)(monthNames[parts.month - 1]!)
                : f.length === 5
                ? monthNames[parts.month - 1]![0]!
                : monthNames[parts.month - 1]!
            case "d":
              return f.length === 1
                ? String(parts.day)
                : f.length === 2
                ? pad2(parts.day)
                : f.length === 3
                ? Str.slice(0, 3)(dayNames[parts.weekday]!)
                : dayNames[parts.weekday]!
            case "h": {
              const hour = twelveHour ? hour12 : parts.hours
              return f.length === 1 ? String(hour) : pad2(hour)
            }
            case "n":
              return f.length === 1 ? String(parts.minutes) : pad2(parts.minutes)
            case "s":
              return f.length === 1 ? String(parts.seconds) : pad2(parts.seconds)
            case ".":
              return "." + Str.padStart(fractionDigits, "0")(String(parts.fraction))
            default:
              return ""
          }
        }
        case "Slash":
          return "/"
        case "Point":
          return "."
        case "Comma":
          return ","
        case "Percent":
          return "%"
        case "Digit":
          return t.char === "0" ? "0" : ""
        default:
          return ""
      }
    }),
    ""
  )
}

// -- Choosing a section ------------------------------------------------------------

const matches = (condition: NonNullable<Section["condition"]>, value: number): boolean => {
  switch (condition.op) {
    case "<":
      return value < condition.value
    case "<=":
      return value <= condition.value
    case ">":
      return value > condition.value
    case ">=":
      return value >= condition.value
    case "=":
      return value === condition.value
    default:
      return value !== condition.value
  }
}

/** The section that shows a number, and whether it shows the number's absolute value. */
const sectionFor = (sections: ReadonlyArray<Section>, value: number): readonly [Section, boolean] => {
  const numeric = Arr.filter(Arr.take(sections, 3), (s) => !Arr.some(s.tokens, (t) => t._tag === "Text") || s.isDate)
  const pool = numeric.length > 0 ? numeric : sections
  if (Arr.some(pool, (s) => s.condition !== undefined)) {
    for (const section of pool) {
      if (section.condition !== undefined && matches(section.condition, value)) return [section, false]
    }
    // The first section without a condition, else the last
    const fallback = Arr.findFirst(pool, (s) => s.condition === undefined)
    const section = fallback._tag === "Some" ? fallback.value : pool[pool.length - 1]!
    return [section, false]
  }
  if (value < 0 && pool.length >= 2) return [pool[1]!, true]
  if (value === 0 && pool.length >= 3) return [pool[2]!, true]
  return [pool[0]!, false]
}

/** Renders a number with a format code. */
export const formatNumber = (value: number, code: string, date1904 = false): string => {
  const sections = parse(code)
  const [section, absolute] = sectionFor(sections, value)
  if (section.isDate) {
    if (value < 0) return Str.repeat(11)("#")
    return formatDateSection(section, value, date1904)
  }
  const shown = absolute ? Math.abs(value) : value
  const text = formatNumberSection(section, Math.abs(shown))
  // A negative number keeps its sign unless its own section shows it
  const rounded = shown < 0 && /[1-9]/.test(text)
  return rounded || (shown < 0 && Arr.some(section.tokens, (t) => t._tag === "General")) ? `-${text}` : text
}

/** Renders text with a format code: its text section, or the text unchanged. */
export const formatText = (value: string, code: string): string => {
  const sections = parse(code)
  const textSection = sections.length >= 4
    ? sections[3]
    : Arr.findFirst(sections, (s) => Arr.some(s.tokens, (t) => t._tag === "Text")).pipe((o) =>
      o._tag === "Some" ? o.value : undefined
    )
  if (textSection === undefined) return value
  return Arr.join(
    Arr.map(textSection.tokens, (t) => t._tag === "Literal" ? t.text : t._tag === "Text" ? value : ""),
    ""
  )
}

/** Whether a format shows numbers as dates or times. */
export const isDateCode = (code: string): boolean => Arr.some(parse(code), (s) => s.isDate)
