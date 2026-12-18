import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Csv from "effect/encoding/Csv"
import * as Stream from "effect/Stream"

export const isNumericText = (value: string): boolean => /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(value)

export const encodeCsvGrid = (
  grid: ReadonlyArray<ReadonlyArray<string>>,
  options?: {
    readonly delimiter?: string | undefined
    readonly newline?: "\n" | "\r\n" | undefined
    readonly bom?: boolean | undefined
  }
): Effect.Effect<string> =>
  Effect.gen(function*() {
    if (grid.length === 0) return options?.bom === true ? "\uFEFF" : ""
    const maxCol = Arr.reduce(grid, 0, (max, row) => Math.max(max, row.length))
    const padded = Arr.map(grid, (row) => row.length === maxCol ? row : Arr.makeBy(maxCol, (c) => row[c] ?? ""))
    const body = yield* Stream.fromIterable(padded).pipe(
      Stream.pipeThroughChannel(Csv.encodeString({ delimiter: options?.delimiter, newline: options?.newline })),
      Stream.runCollect,
      Effect.map(Arr.join(""))
    )
    return options?.bom === true ? `\uFEFF${body}` : body
  })

export const decodeCsvGrid = (
  csv: string,
  options?: {
    readonly delimiter?: string | undefined
    readonly ignoreEmptyLines?: boolean | undefined
  }
): Effect.Effect<ReadonlyArray<ReadonlyArray<string>>, Csv.CsvError> =>
  Stream.make(csv).pipe(
    Stream.pipeThroughChannel(
      Csv.decodeString({
        delimiter: options?.delimiter,
        ignoreEmptyLines: options?.ignoreEmptyLines ?? true
      })
    ),
    Stream.runCollect
  )

export const parseCsvCell = (value: string, parseNumbers: boolean): string | number | null => {
  if (value === "") return null
  if (parseNumbers && isNumericText(value)) {
    const n = Number(value)
    if (Number.isFinite(n)) return n
  }
  return value
}
