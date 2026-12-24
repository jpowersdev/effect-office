/** @internal */

// More characters than any text but a dictionary has
const maxKept = 16_384

/** Keeps what `find` answers for each character; text repeats the same few. */
export const rememberByCharacter = <A extends object | boolean | number>(
  find: (char: string) => A
): (char: string) => A => {
  const known = new Map<string, A>()
  return (char) => {
    const own = known.get(char)
    if (own !== undefined) return own
    const found = find(char)
    if (known.size < maxKept) known.set(char, found)
    return found
  }
}
