/**
 * Pure scale, color, text-measurement and box-layout helpers for DrawingML charts.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import type { Color } from "../colorGlyphs/paint.ts"
import { child, descend, elements } from "../xml.ts"
import type { ChartAxis, ChartTitle, ManualLayout } from "./chartData.ts"
import { colorIn, mixed, type Scheme } from "./drawingColor.ts"
import { degrees } from "./drawingStyle.ts"
import { forAllLevels, readText, type TextContext } from "./drawingText.ts"
import type { Rect } from "./svgCanvas.ts"
import { layoutText, type TextBody } from "./textBody.ts"

/** A computed numeric scale for a value or numeric X axis. */
export interface AxisScale {
  readonly min: number
  readonly max: number
  readonly step: number
  readonly logBase?: number | undefined
  readonly ticks: ReadonlyArray<number>
  readonly reversed: boolean
}

const niceNumber = (range: number, round: boolean): number => {
  if (range <= 0 || !Number.isFinite(range)) return 1
  const exp = Math.floor(Math.log10(range))
  const pow10 = 10 ** exp
  if (pow10 === 0 || !Number.isFinite(pow10)) return range
  const frac = range / pow10
  const nice = round
    ? frac < 1.5 ? 1 : frac < 3 ? 2 : frac < 7 ? 5 : 10
    : frac <= 1
    ? 1
    : frac <= 2
    ? 2
    : frac <= 5
    ? 5
    : 10
  const out = nice * pow10
  return out > 0 && Number.isFinite(out) ? out : range
}

/** Rounds away floating-point noise on tick values (`0.30000000000000004` -> `0.3`) without losing step precision. */
const cleanTick = (v: number, step: number): number => {
  if (Math.abs(v) < step * 1e-9) return 0
  if (step < Math.abs(v) * 1e-12) return v
  const rounded = Number(v.toPrecision(15))
  return Number.isFinite(rounded) ? rounded : v
}

/** Computes a PowerPoint/Excel-like numeric axis scale. */
export const computeScale = (options: {
  readonly dataMin: number
  readonly dataMax: number
  readonly axis?: ChartAxis | undefined
  readonly forceZero?: boolean | undefined
  readonly percent?: boolean | undefined
}): AxisScale => {
  const { axis, dataMax, dataMin, forceZero = false, percent = false } = options
  const reversed = axis?.reversed ?? false
  const logBase = axis?.logBase !== undefined && axis.logBase > 1 ? axis.logBase : undefined

  if (logBase !== undefined) {
    const posMin = dataMin > 0 ? dataMin : 1
    const scaledMax = posMin * logBase
    const posMax = dataMax > posMin ? dataMax : Number.isFinite(scaledMax) ? scaledMax : posMin
    const minExp = axis?.min !== undefined && axis.min > 0
      ? Math.log(axis.min) / Math.log(logBase)
      : Math.floor(Math.log(posMin) / Math.log(logBase) + 1e-12)
    const maxExp = axis?.max !== undefined && axis.max > 0
      ? Math.log(axis.max) / Math.log(logBase)
      : Math.ceil(Math.log(posMax) / Math.log(logBase) - 1e-12)
    let lo = minExp
    let hi = maxExp
    if (axis?.min === undefined && logBase ** lo > posMin) lo -= 1
    if (axis?.max === undefined && logBase ** hi < posMax) hi += 1
    if (axis?.max !== undefined && axis.max > 0 && axis?.min === undefined && lo >= hi - 1e-9) {
      lo = Math.ceil(hi - 1e-9) - 1
    } else if (axis?.min !== undefined && axis.min > 0 && axis?.max === undefined && hi <= lo + 1e-9) {
      hi = Math.floor(lo + 1e-9) + 1
    } else if (hi < lo) {
      const tmp = lo
      lo = hi
      hi = tmp
    } else if (hi <= lo + 1e-9 && axis?.max === undefined) {
      hi = lo + 1
    }
    const rawMin = axis?.min !== undefined && axis.min > 0 ? axis.min : logBase ** lo
    const rawMax = axis?.max !== undefined && axis.max > 0 ? axis.max : logBase ** hi
    let min = axis?.max !== undefined && axis.max > 0 && axis?.min === undefined
      ? (Number.isFinite(rawMin) && rawMin > 0 && rawMin < axis.max
        ? rawMin
        : posMin > 0 && posMin < axis.max
        ? posMin
        : axis.max / logBase > 0 && axis.max / logBase < axis.max
        ? axis.max / logBase
        : Number.MIN_VALUE)
      : Number.isFinite(rawMin) && rawMin > 0
      ? rawMin
      : posMin
    let max = Number.isFinite(rawMax) && rawMax > min
      ? rawMax
      : posMax > min
      ? posMax
      : Number.MAX_VALUE
    if (max <= min) {
      if (axis?.min === undefined && min / logBase > 0) min = min / logBase
      else max = Number.MAX_VALUE
    }
    const tol = Math.min(Math.max(min, max) * 1e-9, Math.max(0, max - min) * 1e-4)
    const cleanLog = (v: number): number => {
      const rounded = Number(v.toPrecision(15))
      return Number.isFinite(rounded) ? rounded : v
    }
    const ticks: Array<number> = []
    const eStart = Math.ceil(lo - 1e-9)
    const eEnd = Math.floor(hi + 1e-9)
    if (Number.isFinite(eStart) && Number.isFinite(eEnd) && eEnd >= eStart) {
      const eCount = eEnd - eStart + 1
      const eStride = Math.max(1, eCount > 50 ? Math.ceil(eCount / 50) : 1)
      for (let k = 0; k < 60; k++) {
        const e = eStart + k * eStride
        if (e > eEnd) break
        const v = cleanLog(logBase ** e)
        if (
          Number.isFinite(v) && v > 0 && Num.between(v, { minimum: min - tol, maximum: max + tol }) &&
          (ticks.length === 0 || v !== ticks[ticks.length - 1])
        ) {
          ticks.push(v)
        }
      }
    }
    if (ticks.length === 0) {
      const cMin = axis?.min !== undefined ? min : cleanLog(min)
      const cMax = axis?.max !== undefined ? max : cleanLog(max)
      if (cMin < cMax && cMin >= min && cMax <= max) ticks.push(cMin, cMax)
      else if (min < max) ticks.push(min, max)
      else ticks.push(min)
    }
    return { min, max, step: logBase, logBase, ticks, reversed }
  }

  let lo = Number.isFinite(dataMin) ? dataMin : 0
  let hi = Number.isFinite(dataMax) ? dataMax : 1
  if (percent) {
    lo = Math.min(0, lo)
    hi = Math.max(1, hi)
  } else if (forceZero) {
    if (lo > 0) lo = 0
    if (hi < 0) hi = 0
  }
  if (lo === hi) {
    if (lo === 0) {
      hi = 1
    } else if (lo > 0) {
      lo = 0
      hi = lo === hi ? hi * 1.2 : hi
    } else {
      hi = 0
    }
  }

  const rawMin = axis?.min ??
    (axis?.max !== undefined && lo >= axis.max
      ? (axis.max > 0
        ? 0
        : (() => {
          const d = Math.max(1, Math.abs(axis.max) * 0.2)
          return Number.isFinite(axis.max - d) ? axis.max - d : -Number.MAX_VALUE
        })())
      : lo)
  const rawMax = axis?.max ?? hi
  const rawDiff = rawMax - rawMin
  const span = rawMax !== rawMin
    ? Number.isFinite(rawDiff) ? Math.abs(rawDiff) : Math.abs(rawMax * 0.5 - rawMin * 0.5)
    : 1
  const targetStep = Number.isFinite(rawDiff)
    ? (span / 5 > 0 ? span / 5 : span)
    : (span / 2.5 > 0 ? span / 2.5 : span)
  const rawStep = axis?.majorUnit !== undefined && axis.majorUnit > 0
    ? axis.majorUnit
    : percent
    ? 0.2
    : niceNumber(targetStep, true)
  const step = rawStep > 0 && Number.isFinite(rawStep) ? rawStep : span

  const rawMinStep = rawMin / step
  const rawMaxStep = rawMax / step
  let min = axis?.min !== undefined
    ? axis.min
    : Number.isFinite(rawMinStep)
    ? Math.floor(rawMinStep) * step
    : rawMin
  let max = axis?.max !== undefined
    ? axis.max
    : Number.isFinite(rawMaxStep)
    ? Math.ceil(rawMaxStep) * step
    : rawMax
  if (!Number.isFinite(min)) min = rawMin
  if (!Number.isFinite(max)) max = rawMax
  // Give a bit of headroom when max lands right on the highest data point (unless percent or explicit)
  if (axis?.max === undefined && !percent && max === rawMax && rawMax > 0 && Number.isFinite(max + step)) max += step
  if (axis?.min === undefined && !percent && min === rawMin && rawMin < 0 && Number.isFinite(min - step)) min -= step
  if (percent && axis?.max === undefined && dataMax <= 1 + 1e-9) max = 1
  if (percent && axis?.min === undefined && dataMin >= -1e-9) min = 0
  if (max <= min) {
    const fallbackSpan = Math.max(step, Math.abs(max) * 0.2, Math.abs(min) * 0.2, 1)
    if (axis?.max !== undefined && axis?.min === undefined) {
      min = Number.isFinite(max - fallbackSpan) ? max - fallbackSpan : -Number.MAX_VALUE
    } else {
      max = Number.isFinite(min + fallbackSpan) ? min + fallbackSpan : Number.MAX_VALUE
    }
  }

  const outMin = axis?.min !== undefined ? min : cleanTick(min, step)
  const outMax = axis?.max !== undefined ? max : cleanTick(max, step)
  const ticks: Array<number> = []
  const ulp = Math.max(Math.abs(outMin), Math.abs(outMax)) * Number.EPSILON * 4
  const countEps = Num.clamp(ulp / step, { minimum: 1e-6, maximum: 0.25 })
  const rawSteps = Number.isFinite(outMax - outMin)
    ? (outMax - outMin) / step + countEps
    : (outMax / step - outMin / step) + countEps
  const maxTicks = 500
  const spanAbs = Number.isFinite(outMax - outMin)
    ? Math.abs(outMax - outMin)
    : Math.abs(outMax * 0.5 - outMin * 0.5) * 2
  const spanTol = Math.max(
    ulp,
    Number.isFinite(spanAbs) ? spanAbs * 1e-4 : Math.abs(outMax * 0.5 - outMin * 0.5) * 2e-4
  )
  const maxTol = Math.min(step * 1e-4, spanTol)
  if (!Number.isFinite(rawSteps)) {
    const fallbackCount = 6
    const halfStep = (outMax * 0.5 - outMin * 0.5) / (fallbackCount - 1)
    for (let i = 0; i < fallbackCount; i++) {
      const raw = i === 0 ? outMin : i === fallbackCount - 1 ? outMax : (outMin * 0.5 + i * halfStep) * 2
      if (
        Number.isFinite(raw) &&
        Num.between(raw, { minimum: outMin, maximum: outMax }) &&
        (ticks.length === 0 || raw > ticks[ticks.length - 1]!)
      ) {
        ticks.push(raw)
      }
    }
  } else {
    const totalSteps = Math.max(0, Math.floor(rawSteps))
    const stride = totalSteps + 1 > maxTicks ? Math.ceil((totalSteps + 1) / maxTicks) : 1
    for (let i = 0; i <= totalSteps && ticks.length < maxTicks; i += stride) {
      const direct = outMin + i * step
      const rawVal = Number.isFinite(direct) ? direct : (outMin * 0.5 + i * (step * 0.5)) * 2
      const raw = i === 0 ? outMin : cleanTick(rawVal, step)
      if (
        Number.isFinite(raw) &&
        Num.between(raw, { minimum: outMin - maxTol, maximum: outMax + maxTol }) &&
        (ticks.length === 0 || raw > ticks[ticks.length - 1]!)
      ) {
        ticks.push(raw)
      }
    }
  }
  const cleanStep = cleanTick(step, step)
  return { min: outMin, max: outMax, step: cleanStep > 0 ? cleanStep : step, ticks, reversed }
}

/** Maps a data value onto `[0, 1]` along `scale` (`0` = min end, `1` = max end, honoring `reversed`). */
export const normalizeValue = (value: number, scale: AxisScale): number => {
  let t: number
  if (scale.logBase !== undefined) {
    if (value <= 0 || scale.min <= 0 || scale.max <= 0) t = 0
    else {
      const logDiff = (a: number, b: number): number => {
        const rel = (a - b) / b
        return Number.isFinite(rel) && Math.abs(rel) < 0.5 ? Math.log1p(rel) : Math.log(a) - Math.log(b)
      }
      const denom = logDiff(scale.max, scale.min)
      t = Option.getOrElse(Num.divide(logDiff(value, scale.min), denom), () => 0)
    }
  } else {
    const denom = scale.max - scale.min
    const num = value - scale.min
    if (Number.isFinite(denom) && Number.isFinite(num)) {
      t = Option.getOrElse(Num.divide(num, denom), () => 0)
    } else {
      t = Option.getOrElse(Num.divide(value * 0.5 - scale.min * 0.5, scale.max * 0.5 - scale.min * 0.5), () => 0)
    }
  }
  return scale.reversed ? 1 - t : t
}

/** Default Office 2013+ accent palette when a theme lacks colors. */
const fallbackAccents: ReadonlyArray<Color> = [
  { red: 68, green: 114, blue: 196, alpha: 1 }, // accent1
  { red: 237, green: 125, blue: 49, alpha: 1 }, // accent2
  { red: 165, green: 165, blue: 165, alpha: 1 }, // accent3
  { red: 255, green: 192, blue: 0, alpha: 1 }, // accent4
  { red: 91, green: 155, blue: 213, alpha: 1 }, // accent5
  { red: 112, green: 173, blue: 71, alpha: 1 } // accent6
]

const white: Color = { red: 255, green: 255, blue: 255, alpha: 1 }
const dark: Color = { red: 0, green: 0, blue: 0, alpha: 1 }

/** Accent color for series/point index `index`, cycling through `accent1..6` and then shades/tints. */
export const seriesColor = (index: number, scheme: Scheme): Color => {
  const slot = ((index % 6) + 6) % 6
  const base = scheme(`accent${slot + 1}`) ?? fallbackAccents[slot]!
  const cycle = Math.floor(index / 6) % 3
  if (cycle === 1) return mixed(base, dark, 0.35)
  if (cycle === 2) return mixed(base, white, 0.4)
  return base
}

/** Default text color for chart labels (`dk1` lightened slightly, as Office 2013+ `#595959` uses). */
export const chartTextColor = (scheme: Scheme): Color => {
  const base = scheme("tx1") ?? scheme("dk1") ?? { red: 0, green: 0, blue: 0, alpha: 1 }
  return mixed(base, white, 0.35)
}

/** Default subtle gray for chart gridlines and axis lines. */
export const chartGridColor = (scheme: Scheme): Color => {
  const base = scheme("tx1") ?? scheme("dk1") ?? { red: 0, green: 0, blue: 0, alpha: 1 }
  return mixed(base, white, 0.85)
}

/** Builds a synthetic DrawingML `<a:rPr>` defaults element for chart text. */
const defaultRunProps = (options: {
  readonly size: number
  readonly bold?: boolean | undefined
  readonly color: Color
}): Xml.Element => ({
  name: "a:defRPr",
  attributes: {
    sz: String(Math.round(options.size * 100)),
    ...(options.bold === true ? { b: "1" } : {})
  },
  children: [
    {
      name: "a:solidFill",
      attributes: {},
      children: [
        {
          name: "a:srgbClr",
          attributes: {
            val: Arr.join(
              Arr.map(
                [options.color.red, options.color.green, options.color.blue],
                (c) => Str.padStart(2, "0")(Math.round(Num.clamp(c, { minimum: 0, maximum: 255 })).toString(16))
              ),
              ""
            )
          },
          children: []
        }
      ]
    },
    { name: "a:latin", attributes: { typeface: "+mn-lt" }, children: [] }
  ]
})

/** Extracts `<a:defRPr>` from a `<c:txPr>` element's first paragraph, if present. */
const txPrDefaults = (txPr: Xml.Element | undefined): Xml.Element | undefined => {
  const def = descend(txPr, "a:p", "a:pPr", "a:defRPr")
  if (def !== undefined) return forAllLevels(def)
  return undefined
}

/** Reads the rotation angle in degrees from a `<c:txPr>`'s `<a:bodyPr rot="..."/>`. */
export const txPrRotation = (txPr: Xml.Element | undefined): number => {
  const bodyPr = child(txPr, "a:bodyPr")
  if (bodyPr?.attributes.rot === undefined) return 0
  const angle = degrees(bodyPr.attributes.rot)
  // PowerPoint writes `-60000000` (-1000 deg) to mean automatic horizontal rotation
  return Math.abs(angle) > 90 ? 0 : angle
}

/** Builds a `TextBody` for a plain chart label (axis tick, legend entry, data label, or plain title). */
export const buildPlainText = (
  text: string,
  options: {
    readonly size: number
    readonly bold?: boolean | undefined
    readonly align?: "l" | "ctr" | "r" | undefined
    readonly wrap?: boolean | undefined
    readonly txPr?: Xml.Element | undefined
    readonly chartTxPr?: Xml.Element | undefined
    readonly color?: Color | undefined
  },
  context: TextContext
): Effect.Effect<TextBody, OfficeError> => {
  const color = options.color ?? chartTextColor(context.drawing.scheme)
  const syntheticBody: Xml.Element = {
    name: "p:txBody",
    attributes: {},
    children: [
      {
        name: "a:bodyPr",
        attributes: {
          lIns: "0",
          tIns: "0",
          rIns: "0",
          bIns: "0",
          wrap: options.wrap === true ? "square" : "none",
          anchor: "ctr"
        },
        children: []
      },
      { name: "a:lstStyle", attributes: {}, children: [] },
      ...Arr.map(Str.split(/\r?\n/)(text), (line): Xml.Element => ({
        name: "a:p",
        attributes: {},
        children: [
          ...(options.align === undefined
            ? []
            : [{ name: "a:pPr", attributes: { algn: options.align }, children: [] }]),
          {
            name: "a:r",
            attributes: {},
            children: [
              { name: "a:rPr", attributes: {}, children: [] },
              { name: "a:t", attributes: {}, children: [line] }
            ]
          }
        ]
      }))
    ]
  }
  return readText(
    syntheticBody,
    {
      lists: [
        txPrDefaults(options.txPr),
        txPrDefaults(options.chartTxPr),
        forAllLevels(defaultRunProps({ size: options.size, bold: options.bold, color }))
      ],
      bodies: []
    },
    context
  )
}

/** Builds a `TextBody` for a rich `<c:title>` or `<c:dLbl>` element. */
export const buildRichText = (
  title: Pick<ChartTitle, "text" | "rich" | "txPr">,
  options: {
    readonly size: number
    readonly bold?: boolean | undefined
    readonly align?: "l" | "ctr" | "r" | undefined
    readonly wrap?: boolean | undefined
    readonly chartTxPr?: Xml.Element | undefined
    readonly color?: Color | undefined
  },
  context: TextContext
): Effect.Effect<TextBody | undefined, OfficeError> => {
  if (title.rich !== undefined) {
    const color = options.color ?? chartTextColor(context.drawing.scheme)
    const bodyPr = child(title.rich, "a:bodyPr")
    const normalized: Xml.Element = {
      ...title.rich,
      name: "p:txBody",
      children: [
        {
          name: "a:bodyPr",
          attributes: {
            lIns: "0",
            tIns: "0",
            rIns: "0",
            bIns: "0",
            anchor: "ctr",
            ...(options.wrap === false ? { wrap: "none" } : {}),
            ...bodyPr?.attributes
          },
          children: bodyPr?.children ?? []
        },
        ...Arr.filter(elements(title.rich), (el) => el.name !== "a:bodyPr")
      ]
    }
    return readText(
      normalized,
      {
        lists: [
          txPrDefaults(title.txPr),
          txPrDefaults(options.chartTxPr),
          forAllLevels(defaultRunProps({ size: options.size, bold: options.bold, color }))
        ],
        bodies: []
      },
      context
    )
  }
  if (title.text === undefined || title.text === "") return Effect.undefined
  return buildPlainText(title.text, { ...options, txPr: title.txPr }, context)
}

/** Measures a `TextBody` inside `maxWidth` (points). */
export const measureText = (
  body: TextBody,
  maxWidth = 10_000
): { readonly width: number; readonly height: number } => {
  const laid = layoutText(body, maxWidth, 10_000)
  return { width: laid.width, height: laid.height }
}

/** Applies a `ManualLayout` to a chart box (`width` x `height` in points). */
export const manualBox = (
  layout: ManualLayout | undefined,
  chartWidth: number,
  chartHeight: number,
  fallback: Rect
): Rect => {
  if (layout === undefined) return fallback
  const x = layout.x !== undefined
    ? (layout.xMode === "factor" ? fallback.x + layout.x * chartWidth : layout.x * chartWidth)
    : fallback.x
  const y = layout.y !== undefined
    ? (layout.yMode === "factor" ? fallback.y + layout.y * chartHeight : layout.y * chartHeight)
    : fallback.y
  const width = layout.w !== undefined
    ? Math.max(1, layout.wMode === "edge" ? layout.w * chartWidth - x : layout.w * chartWidth)
    : fallback.width
  const height = layout.h !== undefined
    ? Math.max(1, layout.hMode === "edge" ? layout.h * chartHeight - y : layout.h * chartHeight)
    : fallback.height
  return { x, y, width, height }
}

/** Applies `c:clrMapOvr` over the slide's color scheme, if present. */
export const chartScheme = (clrMapOvr: Xml.Element | undefined, base: Scheme): Scheme => {
  if (clrMapOvr === undefined) return base
  const override = child(clrMapOvr, "a:overrideClrMapping") ?? clrMapOvr
  return (name) => base(override.attributes[name] ?? name)
}

/** Reads an explicit solid color from `spPr`, if any. */
export const explicitFillColor = (spPr: Xml.Element | undefined, scheme: Scheme): Color | undefined => {
  const solidFill = child(spPr, "a:solidFill")
  return solidFill === undefined ? undefined : colorIn(solidFill, scheme)
}
