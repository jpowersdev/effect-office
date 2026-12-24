/**
 * Renames a font.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Order from "effect/Order"
import * as Str from "effect/String"
import { u16 } from "./shaping/tables.ts"

interface NameRecord {
  readonly platform: number
  readonly encoding: number
  readonly language: number
  readonly id: number
  readonly data: Uint8Array
}

const utf16 = (text: string): Uint8Array => {
  const out = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i++) {
    const unit = Option.getOrElse(Str.charCodeAt(i)(text), () => 0)
    out[i * 2] = unit >> 8
    out[i * 2 + 1] = unit
  }
  return out
}

const byPlace = Order.combineAll<NameRecord>([
  Order.mapInput(Num.Order, (record) => record.platform),
  Order.mapInput(Num.Order, (record) => record.encoding),
  Order.mapInput(Num.Order, (record) => record.language),
  Order.mapInput(Num.Order, (record) => record.id)
])

/** What a font is called for each number of `names`; `undefined` takes a name away. */
export const renamed = (
  table: Uint8Array | undefined,
  names: ReadonlyMap<number, string | undefined>
): Uint8Array => {
  const records: Array<NameRecord> = []
  if (table !== undefined) {
    const texts = u16(table, 4)
    for (let i = 0; i < u16(table, 2); i++) {
      const at = 6 + i * 12
      const [language, id, length, offset] = [
        u16(table, at + 4),
        u16(table, at + 6),
        u16(table, at + 8),
        u16(table, at + 10)
      ]
      const start = texts + offset
      // Languages from 0x8000 on are named in a list that is not written again
      if (at + 12 > table.length || start + length > table.length || language >= 0x8000 || names.has(id)) continue
      records.push({
        platform: u16(table, at),
        encoding: u16(table, at + 2),
        language,
        id,
        data: table.subarray(start, start + length)
      })
    }
  }
  for (const [id, name] of names) {
    if (name !== undefined) records.push({ platform: 3, encoding: 1, language: 0x409, id, data: utf16(name) })
  }
  const sorted = Arr.sort(records, byPlace)
  const texts: Array<Uint8Array> = []
  // The same name is written once
  const places = new Map<string, number>()
  let size = 0
  const placeOfText = (data: Uint8Array): number => {
    const key = Arr.join(Arr.map(Array.from(data), String), ",")
    const known = places.get(key)
    if (known !== undefined) return known
    places.set(key, size)
    texts.push(data)
    size += data.length
    return size - data.length
  }
  const start = 6 + sorted.length * 12
  const header = new Uint8Array(start)
  const view = new DataView(header.buffer)
  view.setUint16(2, sorted.length)
  view.setUint16(4, start)
  for (const [i, { data, encoding, id, language, platform }] of sorted.entries()) {
    const at = 6 + i * 12
    for (const [k, value] of [platform, encoding, language, id, data.length, placeOfText(data)].entries()) {
      view.setUint16(at + k * 2, value)
    }
  }
  return Bytes.concat([header, ...texts])
}
