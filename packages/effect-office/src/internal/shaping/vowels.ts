/**
 * Keeps vowels apart that would look like another one together: a dotted circle goes between them,
 * so that a word cannot be spelled in a way that nobody can see.
 *
 * @internal
 */
import * as Str from "effect/String"
import { Glyph, type GlyphBuffer } from "./buffer.ts"
import { describe } from "./characters.ts"

// For each script, characters and those that cannot follow them, in hexadecimal
const constraints: Readonly<Record<string, string>> = {
  Deva: "905:93a,93b,93e,945,946,949,94a,94b,94c,94f,956,957 906:93a,945,946,947,948 909:941 90f:945,946,947",
  Beng: "985:9be 98b:9c3 98c:9e2",
  Guru: "a05:a3e,a48,a4c a72:a3f,a40,a47 a73:a41,a42,a4b",
  Gujr: "a85:abe,ac5,ac7,ac8,ac9,acb,acc ac5:abe",
  Orya: "b05:b3e b0f:b57 b13:b57",
  Taml: "b85:bc2",
  Telu: "c12:c4c,c55 c3f:c55 c46:c55 c4a:c55",
  Knda: "c89:cbe c8b:cbe c92:ccc",
  Mlym: "d07:d57 d09:d57 d0e:d46 d12:d3e,d57",
  Sinh: "d85:dcf,dd0,dd1 d8b:ddf d8d:dd8 d8f:ddf d91:dca,dd9,dda,ddc,ddd,dde d94:ddf",
  Brah: "11005:11038 1100b:1103e 1100f:11042",
  Khoj: "11200:1122c,11231,11233 11206:1122c 1122c:11230,11231 11240:1122e",
  Sind: "112b0:112e0,112e5,112e6,112e7,112e8",
  Tirh: "11481:114b0 1148b:114ba 1148d:114ba 114aa:114b5,114b6",
  Modi: "11600:11639,1163a 11601:11639,1163a",
  Takr: "11680:116ad,116b4,116b5 11686:116b2"
}

const known = new Map<string, ReadonlyMap<number, ReadonlySet<number>>>()
const constraintsOf = (script: string): ReadonlyMap<number, ReadonlySet<number>> => {
  const own = known.get(script)
  if (own !== undefined) return own
  const read = new Map<number, ReadonlySet<number>>()
  for (const [, first, others] of Str.matchAll(/(\w+):([\w,]+)/g)(constraints[script] ?? "")) {
    read.set(
      Number.parseInt(first!, 16),
      new Set(Array.from(Str.split(",")(others!), (code) => Number.parseInt(code, 16)))
    )
  }
  known.set(script, read)
  return read
}

export const separateVowels = (script: string | undefined, buffer: GlyphBuffer): void => {
  if (buffer.flags.noDottedCircle || script === undefined || constraints[script] === undefined) return
  const own = constraintsOf(script)
  const { info, length } = buffer

  const isIgnorable = (index: number): boolean => index < length && info[index]!.isIgnorable
  /** The character so many after this one, leaving out those that do not show. */
  const peek = (count: number): number => {
    let at = buffer.index
    for (; count > 0 && at < length; count--) {
      do at++
      while (isIgnorable(at))
    }
    return at < length ? info[at]!.id : 0
  }
  const next = (): void => {
    if (!buffer.successful) return
    do buffer.nextGlyph()
    while (buffer.successful && isIgnorable(buffer.index))
  }
  const circle = (): void => {
    const near = buffer.index < length ? info[buffer.index]! : buffer.out[buffer.outLength - 1]!
    const glyph = new Glyph(0x25cc, near.cluster)
    glyph.mask = near.mask
    describe(buffer, glyph)
    buffer.output(glyph)
  }

  buffer.startWriting()
  while (buffer.index + 1 < length && buffer.successful) {
    const start = buffer.outLength
    const first = peek(0)
    // Ra, virama and I would look like the letter II
    if (first === 0x930 && peek(1) === 0x94d && buffer.index + 2 < length && peek(2) === 0x907) {
      next()
      next()
      circle()
      next()
      continue
    }
    const isKeptApart = own.get(first)?.has(peek(1)) === true
    next()
    if (!isKeptApart) continue
    circle()
    next()
    if (script !== "Taml") buffer.unsafeToBreakOut(start, buffer.outLength)
  }
  buffer.finishWriting()
}
