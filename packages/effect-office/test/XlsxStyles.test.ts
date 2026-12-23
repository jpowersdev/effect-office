import { assert, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import { styleReader } from "../src/internal/xlsxStyles.ts"
import { parse } from "../src/internal/xml.ts"

const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`
const xml = (text: string) => parse("test.xml", new TextEncoder().encode(text))

const theme = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>
<a:clrScheme name="t">
  <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
  <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
  <a:dk2><a:srgbClr val="44546A"/></a:dk2>
  <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
  <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
</a:clrScheme></a:themeElements></a:theme>`

const styles = `<styleSheet ${ns}>
<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>
<fonts count="3">
  <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
  <font><b/><i val="0"/><u/><sz val="14"/><color rgb="FFC00000"/><name val="Arial"/></font>
  <font><strike/><sz val="11"/><color indexed="1"/><name val="Calibri"/></font>
</fonts>
<fills count="5">
  <fill><patternFill patternType="none"/></fill>
  <fill><patternFill patternType="gray125"/></fill>
  <fill><patternFill patternType="solid"><fgColor theme="4" tint="0.79998168889431442"/><bgColor indexed="64"/></patternFill></fill>
  <fill><patternFill patternType="solid"><fgColor indexed="2"/></patternFill></fill>
  <fill><gradientFill><stop position="0"><color rgb="FF00FF00"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill>
</fills>
<borders count="2">
  <border><left/><right/><top/><bottom/></border>
  <border><left style="thin"/><right style="none"/><top style="medium"><color theme="4"/></top><bottom/></border>
</borders>
<cellXfs count="6">
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  <xf numFmtId="164" fontId="1" fillId="2" borderId="1"><alignment horizontal="centerContinuous" vertical="top" wrapText="1"/></xf>
  <xf numFmtId="14" fontId="2" fillId="3" borderId="0"/>
  <xf numFmtId="0" fontId="0" fillId="4" borderId="0"/>
  <xf numFmtId="0" fontId="0" fillId="1" borderId="0"/>
  <xf numFmtId="999" fontId="0" fillId="0" borderId="0"/>
</cellXfs>
</styleSheet>`

const customPalette = `<styleSheet ${ns}>
<fills count="1"><fill><patternFill patternType="solid"><fgColor indexed="2"/></patternFill></fill></fills>
<cellXfs count="1"><xf fillId="0"/></cellXfs>
<colors><indexedColors><rgbColor rgb="FF000000"/><rgbColor rgb="FFFFFFFF"/><rgbColor rgb="FF123456"/></indexedColors></colors>
</styleSheet>`

const sample = Effect.gen(function*() {
  const stylesXml = yield* xml(styles)
  const themeXml = yield* xml(theme)
  return styleReader(stylesXml, themeXml)
})

it.effect("reads fonts, theme fills with tint, borders and alignment", () =>
  Effect.gen(function*() {
    const reader = yield* sample
    assert.deepStrictEqual(reader.style(1), {
      bold: true,
      underline: true,
      font: "Arial",
      size: 14,
      color: "C00000",
      fill: "DAE3F3",
      align: "center",
      vAlign: "top",
      wrapText: true,
      border: { top: { color: "4472C4", style: "medium" }, left: "000000" },
      format: "0.0%"
    })
  }))

it.effect("leaves out what the default font already has", () =>
  Effect.gen(function*() {
    const reader = yield* sample
    assert.deepStrictEqual(reader.style(0), {})
  }))

it.effect("reads legacy indexed colours and built-in formats", () =>
  Effect.gen(function*() {
    const reader = yield* sample
    assert.deepStrictEqual(reader.style(2), { strike: true, color: "FFFFFF", fill: "FF0000", format: "m/d/yyyy" })
  }))

it.effect("reads a gradient fill as its first stop", () =>
  Effect.gen(function*() {
    const reader = yield* sample
    assert.strictEqual(reader.style(3).fill, "00FF00")
  }))

it.effect("reads a pattern without a colour as no fill", () =>
  Effect.gen(function*() {
    const reader = yield* sample
    assert.isUndefined(reader.style(4).fill)
  }))

it.effect("treats an unknown format id as General", () =>
  Effect.gen(function*() {
    const reader = yield* sample
    assert.strictEqual(reader.formatCode(5), "General")
  }))

it.effect("uses a workbook's own indexed palette", () =>
  Effect.gen(function*() {
    const reader = yield* xml(customPalette).pipe(Effect.map((x) => styleReader(x, undefined)))
    assert.strictEqual(reader.style(0).fill, "123456")
  }))
