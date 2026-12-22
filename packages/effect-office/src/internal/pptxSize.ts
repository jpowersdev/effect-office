/**
 * Scales what is on a slide, layout or master to a new slide size: shapes stretch with
 * the slide, pictures keep their shape, and tables resize their columns and rows.
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import { child, descend, mapChildren, withAttributes } from "./xml.ts"

/** An attribute scaled by a factor, or nothing when it is missing or not a number. */
const scaled = (element: Xml.Element, name: string, factor: number): Xml.Element => {
  const n = Number(element.attributes[name])
  return element.attributes[name] === undefined || !Number.isFinite(n)
    ? element
    : withAttributes(element, { [name]: String(Math.round(n * factor)) })
}

interface Box {
  readonly x: number
  readonly y: number
  readonly cx: number
  readonly cy: number
}

const boxOf = (xfrm: Xml.Element): Box | undefined => {
  const off = child(xfrm, "a:off")?.attributes
  const ext = child(xfrm, "a:ext")?.attributes
  const box = { x: Number(off?.x), y: Number(off?.y), cx: Number(ext?.cx), cy: Number(ext?.cy) }
  return Arr.every([box.x, box.y, box.cx, box.cy], Number.isFinite) ? box : undefined
}

/** Moves and resizes a transform: stretched, or kept in shape and centered where it would go. */
const scaleTransform = (xfrm: Xml.Element, sx: number, sy: number, keepShape: boolean): Xml.Element => {
  const box = boxOf(xfrm)
  if (box === undefined) return xfrm
  const s = Math.min(sx, sy)
  const [cx, cy] = keepShape ? [box.cx * s, box.cy * s] : [box.cx * sx, box.cy * sy]
  const x = keepShape ? (box.x + box.cx / 2) * sx - cx / 2 : box.x * sx
  const y = keepShape ? (box.y + box.cy / 2) * sy - cy / 2 : box.y * sy
  return mapChildren(xfrm, (node) =>
    node.name === "a:off"
      ? withAttributes(node, { x: String(Math.round(x)), y: String(Math.round(y)) })
      : node.name === "a:ext"
      ? withAttributes(node, { cx: String(Math.round(cx)), cy: String(Math.round(cy)) })
      : node)
}

/** Scales the transform that is a child of `container`, by the name it has there. */
const scaleChildTransform = (
  container: Xml.Element,
  name: string,
  sx: number,
  sy: number,
  keepShape: boolean
): Xml.Element => mapChildren(container, (node) => node.name === name ? scaleTransform(node, sx, sy, keepShape) : node)

const scaleTable = (frame: Xml.Element, sx: number, sy: number): Xml.Element => {
  const scaleRows = (node: Xml.Element): Xml.Element =>
    node.name === "a:tblGrid"
      ? mapChildren(node, (col) => col.name === "a:gridCol" ? scaled(col, "w", sx) : col)
      : node.name === "a:tr"
      ? scaled(node, "h", sy)
      : node
  const graphicData = descend(frame, "a:graphic", "a:graphicData")
  const table = child(graphicData, "a:tbl")
  if (table === undefined) return frame
  return mapChildren(frame, (node) =>
    node.name === "a:graphic"
      ? mapChildren(node, (data) =>
        data.name === "a:graphicData"
          ? mapChildren(data, (tbl) => tbl.name === "a:tbl" ? mapChildren(tbl, scaleRows) : tbl)
          : data)
      : node)
}

const scaleShape = (shape: Xml.Element, sx: number, sy: number): Xml.Element => {
  switch (shape.name) {
    case "p:sp":
    case "p:cxnSp":
      return mapChildren(
        shape,
        (node) => node.name === "p:spPr" ? scaleChildTransform(node, "a:xfrm", sx, sy, false) : node
      )
    case "p:pic":
      return mapChildren(
        shape,
        (node) => node.name === "p:spPr" ? scaleChildTransform(node, "a:xfrm", sx, sy, true) : node
      )
    case "p:grpSp":
      return mapChildren(
        shape,
        (node) => node.name === "p:grpSpPr" ? scaleChildTransform(node, "a:xfrm", sx, sy, false) : node
      )
    case "p:graphicFrame":
      return scaleTable(scaleChildTransform(shape, "p:xfrm", sx, sy, false), sx, sy)
    case "p:contentPart":
      return scaleChildTransform(shape, "p14:xfrm", sx, sy, false)
    // Shapes newer PowerPoint wraps with a fallback for older readers, such as equations and ink
    case "mc:AlternateContent":
      return mapChildren(shape, (branch) =>
        branch.name === "mc:Choice" || branch.name === "mc:Fallback"
          ? mapChildren(branch, (inner) => scaleShape(inner, sx, sy))
          : branch)
    default:
      return shape
  }
}

/** Scales every shape of a slide, layout or master by `sx` across and `sy` down. */
export const scaleSlidePart = (xml: Xml.Element, sx: number, sy: number): Xml.Element =>
  mapChildren(xml, (cSld) =>
    cSld.name === "p:cSld"
      ? mapChildren(cSld, (tree) =>
        tree.name === "p:spTree"
          ? mapChildren(tree, (shape) => scaleShape(shape, sx, sy))
          : tree)
      : cSld)
