/**
 * The table styles that come with PowerPoint. Files name them by their id, and leave the style
 * itself out when it was not PowerPoint that wrote them.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { el } from "../xml.ts"

type Color = readonly [name: string, change?: "alpha" | "tint" | "shade", percent?: number]

type Edge =
  | "none"
  /** A line of the theme, by its number. */
  | { readonly theme: number; readonly color: Color }
  | { readonly width: number; readonly color: Color; readonly double?: boolean }

interface Part {
  readonly bold?: boolean
  readonly text?: string
  readonly edges?: Readonly<Record<string, Edge>>
  readonly fill?: Color | "none"
  readonly themeFill?: Color
}

const colorElement = ([name, change, percent = 0]: Color): Xml.Element =>
  el("a:schemeClr", { val: name }, change === undefined ? [] : [el(`a:${change}`, { val: String(percent * 1000) })])

const edgeElement = (name: string, edge: Edge): Xml.Element =>
  el(`a:${name}`, {}, [
    edge === "none"
      ? el("a:ln", {}, [el("a:noFill")])
      : "theme" in edge
      ? el("a:lnRef", { idx: String(edge.theme) }, [colorElement(edge.color)])
      : el("a:ln", { w: String(edge.width * 12_700), cmpd: edge.double === true ? "dbl" : "sng" }, [
        el("a:solidFill", {}, [colorElement(edge.color)])
      ])
  ])

const partElement = (name: string, { bold, edges = {}, fill, text, themeFill }: Part): Xml.Element =>
  el(`a:${name}`, {}, [
    ...(bold === undefined && text === undefined ? [] : [
      el(
        "a:tcTxStyle",
        bold === true ? { b: "on" } : {},
        text === undefined ? [] : [
          el("a:fontRef", { idx: "minor" }),
          colorElement([text])
        ]
      )
    ]),
    el("a:tcStyle", {}, [
      el("a:tcBdr", {}, Arr.map(Record.toEntries(edges), ([name, edge]) => edgeElement(name, edge!))),
      ...(fill === undefined ? [] : [
        el("a:fill", {}, [fill === "none" ? el("a:noFill") : el("a:solidFill", {}, [colorElement(fill)])])
      ]),
      ...(themeFill === undefined ? [] : [el("a:fillRef", { idx: "1" }, [colorElement(themeFill)])])
    ])
  ])

const sides = ["left", "right", "top", "bottom", "insideH", "insideV"] as const

/** The six edges of a part, those at the sides, over and under it, and between its rows and columns. */
const edgesOf = (left: Edge, right: Edge, top: Edge, bottom: Edge, insideH: Edge, insideV: Edge) =>
  Record.fromEntries(Arr.map([left, right, top, bottom, insideH, insideV], (edge, i) => [sides[i]!, edge] as const))

const allEdges = (edge: Edge) => edgesOf(edge, edge, edge, edge, edge, edge)

type Parts = Readonly<Record<string, Part>>

const line = (width: number, color: string, double = false): Edge => ({ width, color: [color], double })
const themeLine = (theme: number, ...color: Color): Edge => ({ theme, color })

/** Each family of styles, from its color to its parts. */
const families = {
  plain: (): Parts => ({ wholeTbl: { text: "tx1", edges: allEdges("none"), fill: "none" } }),
  grid: (): Parts => ({ wholeTbl: { text: "tx1", edges: allEdges(line(1, "tx1")), fill: "none" } }),
  themed1: (a: string): Parts => {
    const [thin, thick] = [themeLine(1, a), themeLine(2, a)]
    return {
      wholeTbl: { text: "dk1", edges: allEdges(thin), fill: "none" },
      band1H: { fill: [a, "alpha", 40] },
      band1V: { edges: { top: thin, bottom: thin }, fill: [a, "alpha", 40] },
      lastCol: { bold: true, edges: edgesOf(thick, thin, thin, thin, thin, "none") },
      firstCol: { bold: true, edges: edgesOf(thin, thick, thin, thin, thin, "none") },
      lastRow: { bold: true, edges: edgesOf(thin, thin, thick, thick, "none", "none"), fill: "none" },
      firstRow: {
        bold: true,
        text: "lt1",
        edges: edgesOf(thin, thin, thin, themeLine(2, "lt1"), "none", "none"),
        fill: [a]
      }
    }
  },
  themed2: (a: string): Parts => {
    const thin = themeLine(1, a, "tint", 50)
    const [light, thick] = [themeLine(2, "lt1"), themeLine(3, "lt1")]
    return {
      // The whole table has the fill behind its cells
      tblBg: { themeFill: [a] },
      wholeTbl: { text: "lt1", edges: edgesOf(thin, thin, thin, thin, "none", "none"), fill: "none" },
      band1H: { fill: ["lt1", "alpha", 20] },
      band1V: { fill: ["lt1", "alpha", 20] },
      lastCol: { bold: true, edges: { left: light } },
      firstCol: { bold: true, edges: { right: light } },
      lastRow: { bold: true, edges: { top: light }, fill: "none" },
      seCell: { edges: { left: "none", top: "none" } },
      swCell: { edges: { right: "none", top: "none" } },
      firstRow: { bold: true, edges: { bottom: thick }, fill: "none" },
      neCell: { edges: { bottom: "none" } }
    }
  },
  light1: (a: string): Parts => ({
    wholeTbl: { text: "tx1", edges: edgesOf("none", "none", line(1, a), line(1, a), "none", "none"), fill: "none" },
    band1H: { fill: [a, "alpha", 20] },
    band1V: { fill: [a, "alpha", 20] },
    lastCol: { bold: true },
    firstCol: { bold: true },
    lastRow: { bold: true, edges: { top: line(1, a) }, fill: "none" },
    firstRow: { bold: true, edges: { bottom: line(1, a) }, fill: "none" }
  }),
  light2: (a: string): Parts => {
    const thin = themeLine(1, a)
    return {
      wholeTbl: { text: "tx1", edges: edgesOf(thin, thin, thin, thin, "none", "none"), fill: "none" },
      band1H: { edges: { top: thin, bottom: thin } },
      band1V: { edges: { left: thin, right: thin } },
      band2V: { edges: { left: thin, right: thin } },
      lastCol: { bold: true },
      firstCol: { bold: true },
      lastRow: { bold: true, edges: { top: line(4, a, true) } },
      firstRow: { bold: true, text: "bg1", themeFill: [a] }
    }
  },
  light3: (a: string): Parts => ({
    wholeTbl: { text: "tx1", edges: allEdges(line(1, a)), fill: "none" },
    band1H: { fill: [a, "alpha", 20] },
    band1V: { fill: [a, "alpha", 20] },
    lastCol: { bold: true },
    firstCol: { bold: true },
    lastRow: { bold: true, edges: { top: line(4, a, true) }, fill: "none" },
    firstRow: { bold: true, edges: { bottom: line(2, a) }, fill: "none" }
  }),
  medium1: (a: string): Parts => {
    const thin = line(1, a)
    return {
      wholeTbl: { text: "dk1", edges: edgesOf(thin, thin, thin, thin, thin, "none"), fill: ["lt1"] },
      band1H: { fill: [a, "tint", 20] },
      band1V: { fill: [a, "tint", 20] },
      lastCol: { bold: true, text: "dk1" },
      firstCol: { bold: true, text: "dk1" },
      lastRow: { bold: true, text: "dk1", edges: { top: line(3, a) }, fill: ["lt1"] },
      firstRow: { bold: true, text: "lt1", edges: { bottom: line(3, a) }, fill: [a] }
    }
  },
  medium2: (a: string): Parts => ({
    wholeTbl: { text: "dk1", edges: allEdges(line(1, "lt1")), fill: [a, "tint", 20] },
    band1H: { fill: [a, "tint", 40] },
    band1V: { fill: [a, "tint", 40] },
    lastCol: { bold: true, text: "lt1", fill: [a] },
    firstCol: { bold: true, text: "lt1", fill: [a] },
    lastRow: { bold: true, text: "lt1", edges: { top: line(3, "lt1") }, fill: [a] },
    firstRow: { bold: true, text: "lt1", edges: { bottom: line(3, "lt1") }, fill: [a] }
  }),
  medium3: (a: string): Parts => {
    const thick = line(2, "dk1")
    return {
      wholeTbl: { text: "dk1", edges: edgesOf("none", "none", thick, thick, "none", "none"), fill: ["lt1"] },
      band1H: { fill: ["dk1", "tint", 20] },
      band1V: { fill: ["dk1", "tint", 20] },
      lastCol: { bold: true, text: "lt1", fill: [a] },
      firstCol: { bold: true, text: "lt1", fill: [a] },
      lastRow: { bold: true, edges: { top: line(4, "dk1", true) }, fill: ["lt1"] },
      seCell: { bold: true, text: "dk1" },
      swCell: { bold: true, text: "dk1" },
      firstRow: { bold: true, text: "lt1", edges: { bottom: thick }, fill: [a] }
    }
  },
  medium4: (a: string): Parts => ({
    wholeTbl: { text: "dk1", edges: allEdges(line(1, a)), fill: [a, "tint", 20] },
    band1H: { fill: [a, "tint", 40] },
    band1V: { fill: [a, "tint", 40] },
    lastCol: { bold: true },
    firstCol: { bold: true },
    lastRow: { bold: true, edges: { top: line(2, a) }, fill: [a, "tint", 20] },
    firstRow: { bold: true, fill: [a, "tint", 20] }
  }),
  dark1: (a: string): Parts => {
    const thick = line(2, "lt1")
    const [cells, band, end, last]: ReadonlyArray<Color> = a === "dk1"
      ? [[a, "tint", 20], [a, "tint", 40], [a, "tint", 60], [a, "tint", 60]]
      : [[a], [a, "shade", 60], [a, "shade", 60], [a, "shade", 40]]
    return {
      wholeTbl: { text: "lt1", edges: allEdges("none"), fill: cells! },
      band1H: { fill: band! },
      band1V: { fill: band! },
      lastCol: { bold: true, edges: { left: thick }, fill: end! },
      firstCol: { bold: true, edges: { right: thick }, fill: end! },
      lastRow: { bold: true, edges: { top: thick }, fill: last! },
      seCell: { edges: { left: "none" } },
      swCell: { edges: { right: "none" } },
      firstRow: { bold: true, edges: { bottom: thick }, fill: ["dk1"] },
      neCell: { edges: { left: "none" } },
      nwCell: { edges: { right: "none" } }
    }
  },
  dark2: (a: string): Parts => ({
    wholeTbl: { text: "dk1", edges: allEdges("none"), fill: [a, "tint", 20] },
    band1H: { fill: [a, "tint", 40] },
    band1V: { fill: [a, "tint", 40] },
    lastCol: { bold: true },
    firstCol: { bold: true },
    lastRow: { bold: true, edges: { top: line(4, "dk1", true) }, fill: [a, "tint", 20] },
    // The first row has the accent after that of the others
    firstRow: { bold: true, text: "lt1", fill: [`accent${Number(Str.slice(6)(a)) + 1}`] }
  })
}

/** The family and color of each style, by its id. */
const styles: Readonly<Record<string, readonly [family: keyof typeof families, color: string]>> = {
  "2D5ABB26-0587-4C30-8999-92F81FD0307C": ["plain", "dk1"],
  "3C2FFA5D-87B4-456A-9821-1D502468CF0F": ["themed1", "accent1"],
  "284E427A-3D55-4303-BF80-6455036E1DE7": ["themed1", "accent2"],
  "69C7853C-536D-4A76-A0AE-DD22124D55A5": ["themed1", "accent3"],
  "775DCB02-9BB8-47FD-8907-85C794F793BA": ["themed1", "accent4"],
  "35758FB7-9AC5-4552-8A53-C91805E547FA": ["themed1", "accent5"],
  "08FB837D-C827-4EFA-A057-4D05807E0F7C": ["themed1", "accent6"],
  "5940675A-B579-460E-94D1-54222C63F5DA": ["grid", "dk1"],
  "D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7": ["themed2", "accent1"],
  "18603FDC-E32A-4AB5-989C-0864C3EAD2B8": ["themed2", "accent2"],
  "306799F8-075E-4A3A-A7F6-7FBC6576F1A4": ["themed2", "accent3"],
  "E269D01E-BC32-4049-B463-5C60D7B0CCD2": ["themed2", "accent4"],
  "327F97BB-C833-4FB7-BDE5-3F7075034690": ["themed2", "accent5"],
  "638B1855-1B75-4FBE-930C-398BA8C253C6": ["themed2", "accent6"],
  "9D7B26C5-4107-4FEC-AEDC-1716B250A1EF": ["light1", "tx1"],
  "3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5": ["light1", "accent1"],
  "0E3FDE45-AF77-4B5C-9715-49D594BDF05E": ["light1", "accent2"],
  "C083E6E3-FA7D-4D7B-A595-EF9225AFEA82": ["light1", "accent3"],
  "D27102A9-8310-4765-A935-A1911B00CA55": ["light1", "accent4"],
  "5FD0F851-EC5A-4D38-B0AD-8093EC10F338": ["light1", "accent5"],
  "68D230F3-CF80-4859-8CE7-A43EE81993B5": ["light1", "accent6"],
  "7E9639D4-E3E2-4D34-9284-5A2195B3D0D7": ["light2", "tx1"],
  "69012ECD-51FC-41F1-AA8D-1B2483CD663E": ["light2", "accent1"],
  "72833802-FEF1-4C79-8D5D-14CF1EAF98D9": ["light2", "accent2"],
  "F2DE63D5-997A-4646-A377-4702673A728D": ["light2", "accent3"],
  "17292A2E-F333-43FB-9621-5CBBE7FDCDCB": ["light2", "accent4"],
  "5A111915-BE36-4E01-A7E5-04B1672EAD32": ["light2", "accent5"],
  "912C8C85-51F0-491E-9774-3900AFEF0FD7": ["light2", "accent6"],
  "616DA210-FB5B-4158-B5E0-FEB733F419BA": ["light3", "tx1"],
  "BC89EF96-8CEA-46FF-86C4-4CE0E7609802": ["light3", "accent1"],
  "5DA37D80-6434-44D0-A028-1B22A696006F": ["light3", "accent2"],
  "8799B23B-EC83-4686-B30A-512413B5E67A": ["light3", "accent3"],
  "ED083AE6-46FA-4A59-8FB0-9F97EB10719F": ["light3", "accent4"],
  "BDBED569-4797-4DF1-A0F4-6AAB3CD982D8": ["light3", "accent5"],
  "E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3": ["light3", "accent6"],
  "793D81CF-94F2-401A-BA57-92F5A7B2D0C5": ["medium1", "dk1"],
  "B301B821-A1FF-4177-AEE7-76D212191A09": ["medium1", "accent1"],
  "9DCAF9ED-07DC-4A11-8D7F-57B35C25682E": ["medium1", "accent2"],
  "1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90": ["medium1", "accent3"],
  "1E171933-4619-4E11-9A3F-F7608DF75F80": ["medium1", "accent4"],
  "FABFCF23-3B69-468F-B69F-88F6DE6A72F2": ["medium1", "accent5"],
  "10A1B5D5-9B99-4C35-A422-299274C87663": ["medium1", "accent6"],
  "073A0DAA-6AF3-43AB-8588-CEC1D06C72B9": ["medium2", "dk1"],
  "5C22544A-7EE6-4342-B048-85BDC9FD1C3A": ["medium2", "accent1"],
  "21E4AEA4-8DFA-4A89-87EB-49C32662AFE0": ["medium2", "accent2"],
  "F5AB1C69-6EDB-4FF4-983F-18BD219EF322": ["medium2", "accent3"],
  "00A15C55-8517-42AA-B614-E9B94910E393": ["medium2", "accent4"],
  "7DF18680-E054-41AD-8BC1-D1AEF772440D": ["medium2", "accent5"],
  "93296810-A885-4BE3-A3E7-6D5BEEA58F35": ["medium2", "accent6"],
  "8EC20E35-A176-4012-BC5E-935CFFF8708E": ["medium3", "dk1"],
  "6E25E649-3F16-4E02-A733-19D2CDBF48F0": ["medium3", "accent1"],
  "85BE263C-DBD7-4A20-BB59-AAB30ACAA65A": ["medium3", "accent2"],
  "EB344D84-9AFB-497E-A393-DC336BA19D2E": ["medium3", "accent3"],
  "EB9631B5-78F2-41C9-869B-9F39066F8104": ["medium3", "accent4"],
  "74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6": ["medium3", "accent5"],
  "2A488322-F2BA-4B5B-9748-0D474271808F": ["medium3", "accent6"],
  "D7AC3CCA-C797-4891-BE02-D94E43425B78": ["medium4", "dk1"],
  "69CF1AB2-1976-4502-BF36-3FF5EA218861": ["medium4", "accent1"],
  "8A107856-5554-42FB-B03E-39F5DBC370BA": ["medium4", "accent2"],
  "0505E3EF-67EA-436B-97B2-0124C06EBD24": ["medium4", "accent3"],
  "C4B1156A-380E-4F78-BDF5-A606A8083BF9": ["medium4", "accent4"],
  "22838BEF-8BB2-4498-84A7-C5851F593DF1": ["medium4", "accent5"],
  "16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4": ["medium4", "accent6"],
  "E8034E78-7F5D-4C2E-B375-FC64B27BC917": ["dark1", "dk1"],
  "125E5076-3810-47DD-B79F-674D7AD40C01": ["dark1", "accent1"],
  "37CE84F3-28C3-443E-9E96-99CF82512B78": ["dark1", "accent2"],
  "D03447BB-5D67-496B-8E87-E561075AD55C": ["dark1", "accent3"],
  "E929F9F4-4A8F-4326-A1B4-22849713DDAB": ["dark1", "accent4"],
  "8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B": ["dark1", "accent5"],
  "AF606853-7671-496A-8E4F-DF71F8EC918B": ["dark1", "accent6"],
  "5202B0CA-FC54-4496-8BCA-5EF66A818D29": ["dark2", "dk1"],
  "0660B408-B3CF-4A94-85FC-2B1E0A45F4A2": ["dark2", "accent1"],
  "91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28": ["dark2", "accent3"],
  "46F890A9-2807-4EBB-B81D-B2AA78EC7F39": ["dark2", "accent5"]
}

/** The style that PowerPoint has for an id, as a file would write it. */
export const builtInTableStyle = (id: string): Xml.Element | undefined => {
  const key = Str.toUpperCase(Str.replace(/[{}]/g, "")(id))
  const found = Record.has(styles, key) ? styles[key] : undefined
  if (found === undefined) return undefined
  const [family, color] = found
  const { tblBg, ...parts } = families[family](color)
  return el("a:tblStyle", { styleId: id }, [
    ...(tblBg?.themeFill === undefined
      ? []
      : [el("a:tblBg", {}, [el("a:fillRef", { idx: "3" }, [colorElement(tblBg.themeFill)])])]),
    ...Arr.map(Record.toEntries(parts), ([name, part]) => partElement(name, part!))
  ])
}
