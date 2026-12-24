/**
 * Remembers what was worked out for glyphs and characters. Text asks for the same few again and
 * again, so these are plain lists of numbers, which are faster to read than a `Map`.
 *
 * @internal
 */
const pageBits = 8
const pageSize = 1 << pageBits
const unknown = -0x80000000
// A damaged font may name glyphs far beyond those a font can have
const maxKey = 0x10ffff

/** Remembers the number found for each glyph or character. */
export const rememberNumber = (find: (key: number) => number): (key: number) => number => {
  const pages: Array<Int32Array | undefined> = []
  return (key) => {
    if (key > maxKey) return find(key)
    const page = pages[key >>> pageBits]
    if (page !== undefined) {
      const known = page[key & (pageSize - 1)]!
      if (known !== unknown) return known
    }
    const value = find(key)
    // Only whole numbers of 32 bits fit
    if (value !== (value | 0)) return value
    while (pages.length <= key >>> pageBits) pages.push(undefined)
    const own = page ?? new Int32Array(pageSize).fill(unknown)
    own[key & (pageSize - 1)] = value
    pages[key >>> pageBits] = own
    return value
  }
}

/** Remembers what was found for each glyph, or for each place in a table. */
export const rememberValue = <A extends object>(find: (key: number) => A): (key: number) => A => {
  const pages: Array<Array<A | undefined> | undefined> = []
  return (key) => {
    if (key > maxKey) return find(key)
    const page = pages[key >>> pageBits]
    const known = page?.[key & (pageSize - 1)]
    if (known !== undefined) return known
    const value = find(key)
    while (pages.length <= key >>> pageBits) pages.push(undefined)
    const own = page ?? Array.from({ length: pageSize }, () => undefined)
    own[key & (pageSize - 1)] = value
    pages[key >>> pageBits] = own
    return value
  }
}

const maxRemembered = 65536

/** Remembers whether something holds for each glyph, in two bits. */
export const rememberWhether = (find: (glyph: number) => boolean): (glyph: number) => boolean => {
  let known = new Int32Array(0)
  return (glyph) => {
    const at = glyph >>> 4
    const shift = (glyph & 15) * 2
    if (at < known.length) {
      const own = (known[at]! >>> shift) & 3
      if (own !== 0) return own === 1
    }
    const holds = find(glyph)
    if (glyph >= maxRemembered) return holds
    if (at >= known.length) {
      const longer = new Int32Array(Math.max(at + 1, known.length * 2))
      longer.set(known)
      known = longer
    }
    known[at]! |= (holds ? 1 : 2) << shift
    return holds
  }
}
