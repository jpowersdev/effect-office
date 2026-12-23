/**
 * Reads hex colours into the numbers of a pixel.
 *
 * @internal
 */
import * as Str from "effect/String"

/** The red, green and blue of a colour such as `0F172A` or `#fff`. Anything else is black. */
export const hexChannels = (hex: string): readonly [r: number, g: number, b: number] => {
  const clean = Str.replace(/^#/, "")(hex)
  const long = clean.length === 3 ? Str.replace(/(.)(.)(.)/, "$1$1$2$2$3$3")(clean) : clean
  const value = /^[0-9a-f]{6}/i.test(long) ? Number.parseInt(Str.slice(0, 6)(long), 16) : 0
  return [value >> 16, (value >> 8) & 255, value & 255]
}
