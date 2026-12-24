import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import { el } from "./xml.ts"

export const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main"
export const presentation = "http://schemas.openxmlformats.org/presentationml/2006/main"
export const relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

export const xmlns = { "xmlns:a": drawing, "xmlns:r": relationships, "xmlns:p": presentation }

/** English Metric Units, 914,400 to the inch. */
export const emu = (inches: number): string => String(Math.round(inches * 914_400))

export interface Box {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

export const transform = (box: Box): Xml.Element =>
  el("a:xfrm", {}, [
    el("a:off", { x: emu(box.x), y: emu(box.y) }),
    el("a:ext", { cx: emu(box.width), cy: emu(box.height) })
  ])

/** The root of a shape tree, which is itself a group. */
export const shapeTree = (shapes: ReadonlyArray<Xml.Element>): Xml.Element =>
  el("p:spTree", {}, [
    el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
    el("p:grpSpPr"),
    ...shapes
  ])

const color = (name: string, hex: string) => el(`a:${name}`, {}, [el("a:srgbClr", { val: hex })])
const font = (name: string, typeface: string) =>
  el(`a:${name}`, {}, [el("a:latin", { typeface }), el("a:ea", { typeface: "" }), el("a:cs", { typeface: "" })])
const schemeFill = (name: string) => el("a:solidFill", {}, [el("a:schemeClr", { val: name })])

// The schema asks for three of each, for subtle, moderate and intense effects
export const theme = el("a:theme", { "xmlns:a": drawing, name: "Office" }, [
  el("a:themeElements", {}, [
    el("a:clrScheme", { name: "Office" }, [
      color("dk1", "000000"),
      color("lt1", "FFFFFF"),
      color("dk2", "1F2937"),
      color("lt2", "E5E7EB"),
      color("accent1", "2563EB"),
      color("accent2", "EA580C"),
      color("accent3", "16A34A"),
      color("accent4", "CA8A04"),
      color("accent5", "9333EA"),
      color("accent6", "0891B2"),
      color("hlink", "2563EB"),
      color("folHlink", "9333EA")
    ]),
    el("a:fontScheme", { name: "Office" }, [font("majorFont", "Arial"), font("minorFont", "Arial")]),
    el("a:fmtScheme", { name: "Office" }, [
      el("a:fillStyleLst", {}, Arr.makeBy(3, () => schemeFill("phClr"))),
      el("a:lnStyleLst", {}, Arr.makeBy(3, (n) => el("a:ln", { w: String(6350 * (n + 1)) }, [schemeFill("phClr")]))),
      el("a:effectStyleLst", {}, Arr.makeBy(3, () => el("a:effectStyle", {}, [el("a:effectLst")]))),
      el("a:bgFillStyleLst", {}, Arr.makeBy(3, () => schemeFill("phClr")))
    ])
  ])
])

interface Placeholder extends Box {
  readonly name: string
  readonly type: string
  readonly index?: string
  readonly center?: boolean
  readonly noBullet?: boolean
}

const placeholder = (options: Placeholder, id: number): Xml.Element =>
  el("p:sp", {}, [
    el("p:nvSpPr", {}, [
      el("p:cNvPr", { id: String(id + 2), name: options.name }),
      el("p:cNvSpPr", {}, [el("a:spLocks", { noGrp: "1" })]),
      el("p:nvPr", {}, [
        el("p:ph", { type: options.type, ...(options.index === undefined ? {} : { idx: options.index }) })
      ])
    ]),
    el("p:spPr", {}, [transform(options), el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])]),
    el("p:txBody", {}, [
      el("a:bodyPr", options.center === true ? { anchor: "ctr" } : {}, [el("a:normAutofit")]),
      el(
        "a:lstStyle",
        {},
        options.center === true
          ? [el("a:lvl1pPr", { marL: "0", indent: "0", algn: "ctr" }, [el("a:buNone")])]
          : options.noBullet === true
          ? [el("a:lvl1pPr", { marL: "0", indent: "0" }, [el("a:buNone")])]
          : []
      ),
      el("a:p", {}, [el("a:r", {}, [el("a:rPr", { lang: "en-US" }), el("a:t", {}, [options.name])])])
    ])
  ])

const title: Placeholder = { name: "Title", type: "title", x: 0.75, y: 0.4, width: 11.83, height: 1.2 }
const content: Placeholder = {
  name: "Content",
  type: "obj",
  index: "1",
  x: 0.75,
  y: 1.8,
  width: 11.83,
  height: 5
}
// The date, footer and slide number along the bottom, which a slide shows once it fills them
const chrome: ReadonlyArray<Placeholder & { readonly align: string }> = [
  { name: "Date", type: "dt", index: "10", align: "l", x: 0.75, y: 6.95, width: 2.95, height: 0.4 },
  { name: "Footer", type: "ftr", index: "11", align: "ctr", x: 4.42, y: 6.95, width: 4.5, height: 0.4 },
  { name: "Slide Number", type: "sldNum", index: "12", align: "r", x: 9.63, y: 6.95, width: 2.95, height: 0.4 }
]

const chromePlaceholders = (from: number): ReadonlyArray<Xml.Element> =>
  Arr.map(chrome, (options, index) =>
    el("p:sp", {}, [
      el("p:nvSpPr", {}, [
        el("p:cNvPr", { id: String(from + index), name: options.name }),
        el("p:cNvSpPr", {}, [el("a:spLocks", { noGrp: "1" })]),
        el("p:nvPr", {}, [el("p:ph", { type: options.type, sz: "quarter", idx: options.index! })])
      ]),
      el("p:spPr", {}, [transform(options), el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])]),
      el("p:txBody", {}, [
        el("a:bodyPr", { anchor: "ctr" }, [el("a:normAutofit")]),
        el("a:lstStyle", {}, [
          el("a:lvl1pPr", { algn: options.align }, [
            el("a:defRPr", { sz: "1200" }, [
              el("a:solidFill", {}, [
                el("a:schemeClr", { val: "tx1" }, [el("a:lumMod", { val: "65000" }), el("a:lumOff", { val: "35000" })])
              ])
            ])
          ])
        ]),
        el(
          "a:p",
          {},
          options.type === "sldNum"
            ? [
              el("a:fld", { id: "{7D1F3A52-6C0B-4E8E-9B53-2A41C7E0D916}", type: "slidenum" }, [
                el("a:rPr", { lang: "en-US" }),
                el("a:t", {}, ["\u2039#\u203a"])
              ])
            ]
            : [el("a:endParaRPr", { lang: "en-US" })]
        )
      ])
    ]))

const masterBody: Placeholder = { ...content, type: "body" }

const common = (shapes: ReadonlyArray<Placeholder>, attributes: { readonly [name: string]: string } = {}) =>
  el("p:cSld", attributes, [
    shapeTree([...Arr.map(shapes, placeholder), ...chromePlaceholders(shapes.length + 2)])
  ])

const inheritColors = el("p:clrMapOvr", {}, [el("a:masterClrMapping")])

const layout = (name: string, type: string, shapes: ReadonlyArray<Placeholder>) =>
  el("p:sldLayout", { ...xmlns, type, preserve: "1" }, [common(shapes, { name }), inheritColors])

export const layouts = [
  layout("Title Slide", "title", [
    { name: "Title", type: "ctrTitle", center: true, x: 1.5, y: 2, width: 10.33, height: 1.8 },
    { name: "Subtitle", type: "subTitle", index: "1", center: true, x: 1.5, y: 3.9, width: 10.33, height: 1.2 }
  ]),
  layout("Title and Content", "obj", [title, content]),
  layout("Title Only", "titleOnly", [title]),
  layout("Blank", "blank", []),
  layout("Section Header", "secHead", [
    { name: "Title", type: "title", center: true, x: 1.2, y: 2.3, width: 10.93, height: 1.5 },
    { name: "Subtitle", type: "body", index: "1", center: true, x: 1.2, y: 4.0, width: 10.93, height: 1.2 }
  ]),
  layout("Two Content", "twoObj", [
    title,
    { name: "Left Content", type: "obj", index: "1", x: 0.75, y: 1.8, width: 5.75, height: 5 },
    { name: "Right Content", type: "obj", index: "2", x: 6.83, y: 1.8, width: 5.75, height: 5 }
  ]),
  layout("Comparison", "twoTxTwoObj", [
    title,
    { name: "Left Heading", type: "body", index: "1", noBullet: true, x: 0.75, y: 1.7, width: 5.75, height: 0.65 },
    { name: "Left Content", type: "obj", index: "2", x: 0.75, y: 2.45, width: 5.75, height: 4.35 },
    { name: "Right Heading", type: "body", index: "3", noBullet: true, x: 6.83, y: 1.7, width: 5.75, height: 0.65 },
    { name: "Right Content", type: "obj", index: "4", x: 6.83, y: 2.45, width: 5.75, height: 4.35 }
  ]),
  layout("Picture with Caption", "picTx", [
    { name: "Title", type: "title", x: 0.75, y: 0.4, width: 11.83, height: 1.1 },
    { name: "Picture", type: "pic", index: "1", x: 0.75, y: 1.7, width: 7.4, height: 5.1 },
    { name: "Caption", type: "body", index: "2", noBullet: true, x: 8.45, y: 1.7, width: 4.13, height: 5.1 }
  ])
]

const textLevel = (level: number, size: number, bullet: boolean, bold = false) =>
  el(`a:lvl${level + 1}pPr`, {
    marL: bullet ? String(228_600 + 457_200 * level) : "0",
    indent: bullet ? "-228600" : "0",
    algn: "l"
  }, [
    el("a:spcBef", {}, [el("a:spcPts", { val: bullet ? "1000" : "0" })]),
    ...(bullet ? [el("a:buFont", { typeface: "Arial" }), el("a:buChar", { char: "•" })] : [el("a:buNone")]),
    el("a:defRPr", { sz: String(size * 100), ...(bold ? { b: "1" } : {}) }, [
      schemeFill("tx1"),
      el("a:latin", { typeface: bullet ? "+mn-lt" : "+mj-lt" })
    ])
  ])

/** `layoutIds` are the relationship ids of the layouts. */
export const master = (layoutIds: ReadonlyArray<string>): Xml.Element =>
  el("p:sldMaster", xmlns, [
    el("p:cSld", {}, [
      el("p:bg", {}, [el("p:bgPr", {}, [schemeFill("bg1"), el("a:effectLst")])]),
      shapeTree([...Arr.map([title, masterBody], placeholder), ...chromePlaceholders(4)])
    ]),
    el("p:clrMap", {
      bg1: "lt1",
      tx1: "dk1",
      bg2: "lt2",
      tx2: "dk2",
      accent1: "accent1",
      accent2: "accent2",
      accent3: "accent3",
      accent4: "accent4",
      accent5: "accent5",
      accent6: "accent6",
      hlink: "hlink",
      folHlink: "folHlink"
    }),
    // Master and layout ids share one space that starts at 2^31
    el(
      "p:sldLayoutIdLst",
      {},
      Arr.map(layoutIds, (id, index) => el("p:sldLayoutId", { id: String(2_147_483_649 + index), "r:id": id }))
    ),
    el("p:txStyles", {}, [
      el("p:titleStyle", {}, [textLevel(0, 40, false, true)]),
      el("p:bodyStyle", {}, Arr.makeBy(3, (level) => textLevel(level, 22 - level * 3, true))),
      el("p:otherStyle")
    ])
  ])
