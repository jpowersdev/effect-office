import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"

export interface Address {
  readonly column: number
  readonly row: number
}

export const tryParseAddress = (address: string): Address | undefined => {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(address)
  if (match === null) return undefined
  const column = columnNumber(match[1]!)
  const row = Number(match[2])
  if (column > 16_384 || row > 1_048_576) return undefined
  return { column, row }
}

/** Throws, because an address comes from the code rather than from a file. */
export const parseAddress = (address: string): Address => {
  const parsed = tryParseAddress(address)
  if (parsed === undefined) {
    throw OfficeError.make({ reason: Unsupported.make({ message: `"${address}" is not the address of a cell` }) })
  }
  return parsed
}

export const parseColumn = (name: string): number => {
  const match = /^([A-Z]{1,3})$/.exec(name)
  const column = match === null ? 0 : columnNumber(match[1]!)
  if (match === null || column > 16_384) {
    throw OfficeError.make({ reason: Unsupported.make({ message: `"${name}" is not the name of a column` }) })
  }
  return column
}

const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"

const columnNumber = (letters: string): number => {
  let n = 0
  for (const letter of letters) n = n * 26 + Number.parseInt(letter, 36) - 9
  return n
}

export const columnName = (column: number): string => {
  if (!Number.isInteger(column) || column < 1) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Column index must be a positive integer, got ${column}` })
    })
  }
  let name = ""
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26)) name = alphabet[(n - 1) % 26]! + name
  return name
}

export const formatAddress = (column: number, row: number): string => {
  if (!Number.isInteger(row) || row < 1) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Row index must be a positive integer, got ${row}` })
    })
  }
  return `${columnName(column)}${row}`
}

// Days from Excel's epoch to 1970-01-01, and between its two epochs
const unixEpoch = 25_569
const epoch1904 = 1462
const day = 86_400_000

/** Excel believes 1900 was a leap year, so serials before March 1900 are one day off. */
export const toSerial = (millis: number, date1904: boolean): number => {
  const serial = millis / day + unixEpoch
  return date1904 ? serial - epoch1904 : serial < 61 ? serial - 1 : serial
}

export const fromSerial = (serial: number, date1904: boolean): number => {
  const days = date1904 ? serial + epoch1904 : serial < 60 ? serial + 1 : serial
  return Math.round((days - unixEpoch) * day)
}

// Ids of the built-in formats that show a date
const dateFormats = [[14, 22], [27, 36], [45, 45], [47, 47], [50, 58]] as const

/** Whether a number format shows a date. Elapsed times, such as `[h]:mm`, are numbers. */
export const isDateFormat = (id: number, code: string | undefined): boolean => {
  if (code === undefined) {
    return Arr.some(dateFormats, ([minimum, maximum]) => Num.between(id, { minimum, maximum }))
  }
  if (/\[(h+|m+|s+)\]/i.test(code)) return false
  // Quoted text, escaped characters, colors and locales are not date fields
  const fields = Str.replaceAll(/"[^"]*"|\\.|[_*].|\[[^\]]*\]/g, "")(code)
  return /[dmyhs]/i.test(Str.split(";")(fields)[0])
}
