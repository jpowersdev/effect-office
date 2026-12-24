/**
 * Draws the glyph programs of CFF (Type 2) and Type 1 fonts.
 *
 * @internal
 */
import { clamp, Path } from "./geometry.ts"

/** Programs that run longer than this are damaged or hostile. */
const maxOperations = 200_000
const maxDepth = 12

export type Subroutines = ReadonlyArray<Uint8Array>

/** A glyph made of two others: a base and an accent, by their codes in StandardEncoding. */
export interface Accented {
  readonly base: number
  readonly accent: number
  readonly dx: number
  readonly dy: number
}

export interface Drawn {
  readonly path: Path
  readonly width: number | undefined
  readonly accented: Accented | undefined
}

const biasOf = (subroutines: Subroutines): number =>
  subroutines.length < 1240 ? 107 : subroutines.length < 33_900 ? 1131 : 32_768

/** How the glyphs of a CFF2 font vary at one place in its design space. */
export interface Blending {
  /** The set of regions a glyph uses until it names another. */
  readonly set: number
  /** How much each region of a set counts. */
  readonly partsOf: (set: number) => ReadonlyArray<number>
}

/**
 * Runs a Type 2 charstring. `width` is the difference from the font's nominal width, when
 * the program gives one. The programs of CFF2 fonts, which have `blending`, never do.
 */
export const drawType2 = (
  program: Uint8Array,
  global: Subroutines,
  local: Subroutines,
  blending?: Blending
): Drawn => {
  const path = new Path()
  const stack: Array<number> = []
  const storage: Array<number> = []
  let x = 0
  let y = 0
  let stems = 0
  let width: number | undefined
  let widthRead = blending !== undefined
  let parts = blending?.partsOf(blending.set) ?? []
  let open = false
  let operations = 0
  let accented: Accented | undefined

  const takeWidth = (extra: boolean) => {
    if (!widthRead && extra) width = stack.shift()
    widthRead = true
  }
  const move = (dx: number, dy: number) => {
    if (open) path.close()
    open = true
    x += dx
    y += dy
    path.move(x, y)
  }
  const line = (dx: number, dy: number) => {
    x += dx
    y += dy
    path.line(x, y)
  }
  const curve = (a: number, b: number, c: number, d: number, e: number, f: number) => {
    const x1 = x + a
    const y1 = y + b
    const x2 = x1 + c
    const y2 = y1 + d
    x = x2 + e
    y = y2 + f
    path.cubic(x1, y1, x2, y2, x, y)
  }
  const countStems = () => {
    takeWidth(stack.length % 2 === 1)
    stems += stack.length >> 1
    stack.length = 0
  }
  const pop = (): number => stack.pop() ?? 0

  /** Runs a program and tells whether the glyph is finished. */
  const run = (code: Uint8Array, depth: number): boolean => {
    let at = 0
    while (at < code.length) {
      if (++operations > maxOperations) return true
      const op = code[at++]!
      if (op >= 32 || op === 28) {
        if (op === 28) {
          stack.push(((code[at]! << 24) | (code[at + 1]! << 16)) >> 16)
          at += 2
        } else if (op < 247) stack.push(op - 139)
        else if (op < 251) stack.push((op - 247) * 256 + code[at++]! + 108)
        else if (op < 255) stack.push(-(op - 251) * 256 - code[at++]! - 108)
        else {
          stack.push(((code[at]! << 24) | (code[at + 1]! << 16) | (code[at + 2]! << 8) | code[at + 3]!) / 65_536)
          at += 4
        }
        continue
      }
      const n = stack.length
      switch (op) {
        case 1: // hstem
        case 3: // vstem
        case 18: // hstemhm
        case 23: // vstemhm
          countStems()
          break
        case 19: // hintmask
        case 20: // cntrmask
          countStems()
          at += (stems + 7) >> 3
          break
        case 21: // rmoveto
          takeWidth(n > 2)
          move(stack[stack.length - 2] ?? 0, stack[stack.length - 1] ?? 0)
          stack.length = 0
          break
        case 22: // hmoveto
          takeWidth(n > 1)
          move(stack[stack.length - 1] ?? 0, 0)
          stack.length = 0
          break
        case 4: // vmoveto
          takeWidth(n > 1)
          move(0, stack[stack.length - 1] ?? 0)
          stack.length = 0
          break
        case 5: // rlineto
          for (let i = 0; i + 1 < n; i += 2) line(stack[i]!, stack[i + 1]!)
          stack.length = 0
          break
        case 6: // hlineto
        case 7: { // vlineto
          let horizontal = op === 6
          for (let i = 0; i < n; i++) {
            if (horizontal) line(stack[i]!, 0)
            else line(0, stack[i]!)
            horizontal = !horizontal
          }
          stack.length = 0
          break
        }
        case 8: // rrcurveto
          for (let i = 0; i + 5 < n; i += 6) {
            curve(stack[i]!, stack[i + 1]!, stack[i + 2]!, stack[i + 3]!, stack[i + 4]!, stack[i + 5]!)
          }
          stack.length = 0
          break
        case 24: { // rcurveline
          let i = 0
          for (; i + 7 < n; i += 6) {
            curve(stack[i]!, stack[i + 1]!, stack[i + 2]!, stack[i + 3]!, stack[i + 4]!, stack[i + 5]!)
          }
          line(stack[i] ?? 0, stack[i + 1] ?? 0)
          stack.length = 0
          break
        }
        case 25: { // rlinecurve
          let i = 0
          for (; i + 7 < n; i += 2) line(stack[i]!, stack[i + 1]!)
          if (i + 5 < n) curve(stack[i]!, stack[i + 1]!, stack[i + 2]!, stack[i + 3]!, stack[i + 4]!, stack[i + 5]!)
          stack.length = 0
          break
        }
        case 26: { // vvcurveto
          let i = n % 4 === 1 ? 1 : 0
          let first = i === 1 ? stack[0]! : 0
          for (; i + 3 < n; i += 4) {
            curve(first, stack[i]!, stack[i + 1]!, stack[i + 2]!, 0, stack[i + 3]!)
            first = 0
          }
          stack.length = 0
          break
        }
        case 27: { // hhcurveto
          let i = n % 4 === 1 ? 1 : 0
          let first = i === 1 ? stack[0]! : 0
          for (; i + 3 < n; i += 4) {
            curve(stack[i]!, first, stack[i + 1]!, stack[i + 2]!, stack[i + 3]!, 0)
            first = 0
          }
          stack.length = 0
          break
        }
        case 30: // vhcurveto
        case 31: { // hvcurveto
          let horizontal = op === 31
          for (let i = 0; i + 3 < n; i += 4) {
            const last = n - i === 5 ? stack[i + 4]! : 0
            if (horizontal) curve(stack[i]!, 0, stack[i + 1]!, stack[i + 2]!, last, stack[i + 3]!)
            else curve(0, stack[i]!, stack[i + 1]!, stack[i + 2]!, stack[i + 3]!, last)
            horizontal = !horizontal
          }
          stack.length = 0
          break
        }
        case 10: // callsubr
        case 29: { // callgsubr
          const from = op === 10 ? local : global
          const subroutine = from[pop() + biasOf(from)]
          if (subroutine === undefined || depth >= maxDepth) return true
          if (run(subroutine, depth + 1)) return true
          break
        }
        case 11: // return
          return false
        case 14: // endchar
          takeWidth(n === 1 || n === 5)
          if (stack.length >= 4) {
            accented = { dx: stack[0]!, dy: stack[1]!, base: stack[2]!, accent: stack[3]! }
          }
          return true
        case 15: // vsindex
          if (blending !== undefined) parts = blending.partsOf(pop())
          stack.length = 0
          break
        case 16: { // blend
          if (blending === undefined) {
            stack.length = 0
            break
          }
          const count = pop()
          const from = stack.length - count * (parts.length + 1)
          if (count < 0 || from < 0) return true
          for (let i = 0; i < count; i++) {
            for (const [region, part] of parts.entries()) {
              stack[from + i]! += stack[from + count + i * parts.length + region]! * part
            }
          }
          stack.length = from + count
          break
        }
        case 12: {
          const escaped = code[at++]!
          switch (escaped) {
            case 34: // hflex
              curve(stack[0]!, 0, stack[1]!, stack[2]!, stack[3]!, 0)
              curve(stack[4]!, 0, stack[5]!, -stack[2]!, stack[6]!, 0)
              stack.length = 0
              break
            case 35: // flex
              curve(stack[0]!, stack[1]!, stack[2]!, stack[3]!, stack[4]!, stack[5]!)
              curve(stack[6]!, stack[7]!, stack[8]!, stack[9]!, stack[10]!, stack[11]!)
              stack.length = 0
              break
            case 36: { // hflex1
              const startY = y
              curve(stack[0]!, stack[1]!, stack[2]!, stack[3]!, stack[4]!, 0)
              curve(stack[5]!, 0, stack[6]!, stack[7]!, stack[8]!, startY - (y + stack[7]!))
              stack.length = 0
              break
            }
            case 37: { // flex1
              const startX = x
              const startY = y
              const dx = stack[0]! + stack[2]! + stack[4]! + stack[6]! + stack[8]!
              const dy = stack[1]! + stack[3]! + stack[5]! + stack[7]! + stack[9]!
              curve(stack[0]!, stack[1]!, stack[2]!, stack[3]!, stack[4]!, stack[5]!)
              const flat = Math.abs(dx) > Math.abs(dy)
              const x5 = x + stack[6]! + stack[8]!
              const y5 = y + stack[7]! + stack[9]!
              curve(
                stack[6]!,
                stack[7]!,
                stack[8]!,
                stack[9]!,
                flat ? stack[10]! : startX - x5,
                flat ? startY - y5 : stack[10]!
              )
              stack.length = 0
              break
            }
            case 3: {
              const b = pop()
              const a = pop()
              stack.push(a !== 0 && b !== 0 ? 1 : 0)
              break
            }
            case 4: {
              const b = pop()
              const a = pop()
              stack.push(a !== 0 || b !== 0 ? 1 : 0)
              break
            }
            case 5:
              stack.push(pop() === 0 ? 1 : 0)
              break
            case 9:
              stack.push(Math.abs(pop()))
              break
            case 10: {
              const b = pop()
              stack.push(pop() + b)
              break
            }
            case 11: {
              const b = pop()
              stack.push(pop() - b)
              break
            }
            case 12: {
              const b = pop()
              stack.push(pop() / (b === 0 ? 1 : b))
              break
            }
            case 14:
              stack.push(-pop())
              break
            case 15: {
              const b = pop()
              stack.push(pop() === b ? 1 : 0)
              break
            }
            case 18:
              pop()
              break
            case 20: {
              const index = pop()
              storage[index & 31] = pop()
              break
            }
            case 21:
              stack.push(storage[pop() & 31] ?? 0)
              break
            case 22: {
              const v2 = pop()
              const v1 = pop()
              const b = pop()
              const a = pop()
              stack.push(v1 <= v2 ? a : b)
              break
            }
            case 23:
              stack.push(0.5)
              break
            case 24: {
              const b = pop()
              stack.push(pop() * b)
              break
            }
            case 26:
              stack.push(Math.sqrt(Math.max(0, pop())))
              break
            case 27: {
              const a = pop()
              stack.push(a, a)
              break
            }
            case 28: {
              const b = pop()
              const a = pop()
              stack.push(b, a)
              break
            }
            case 29: {
              const index = Math.max(0, pop())
              stack.push(stack[stack.length - 1 - index] ?? 0)
              break
            }
            case 30: {
              const by = pop()
              const size = clamp(pop(), 0, stack.length)
              if (size > 0) {
                const top = stack.splice(stack.length - size, size)
                for (let i = 0; i < size; i++) stack.push(top[(((i - by) % size) + size) % size]!)
              }
              break
            }
            default:
              stack.length = 0
          }
          break
        }
        default:
          stack.length = 0
      }
    }
    return false
  }

  run(program, 0)
  if (open) path.close()
  return { path, width, accented }
}

/** Runs a Type 1 charstring, already decrypted. */
export const drawType1 = (
  program: Uint8Array,
  subroutines: ReadonlyMap<number, Uint8Array>
): Drawn => {
  const path = new Path()
  const stack: Array<number> = []
  const postscript: Array<number> = []
  let x = 0
  let y = 0
  let bearing = 0
  let width: number | undefined
  let operations = 0
  let accented: Accented | undefined
  /** The points of a flex, which are written as moves. */
  let flex: Array<number> | undefined

  const move = (dx: number, dy: number) => {
    x += dx
    y += dy
    if (flex === undefined) path.move(x, y)
    else flex.push(x, y)
  }
  const line = (dx: number, dy: number) => {
    x += dx
    y += dy
    path.line(x, y)
  }
  const curve = (a: number, b: number, c: number, d: number, e: number, f: number) => {
    const x1 = x + a
    const y1 = y + b
    const x2 = x1 + c
    const y2 = y1 + d
    x = x2 + e
    y = y2 + f
    path.cubic(x1, y1, x2, y2, x, y)
  }

  const run = (code: Uint8Array, depth: number): boolean => {
    let at = 0
    while (at < code.length) {
      if (++operations > maxOperations) return true
      const op = code[at++]!
      if (op >= 32) {
        if (op < 247) stack.push(op - 139)
        else if (op < 251) stack.push((op - 247) * 256 + code[at++]! + 108)
        else if (op < 255) stack.push(-(op - 251) * 256 - code[at++]! - 108)
        else {
          stack.push((code[at]! << 24) | (code[at + 1]! << 16) | (code[at + 2]! << 8) | code[at + 3]!)
          at += 4
        }
        continue
      }
      switch (op) {
        case 13: // hsbw
          bearing = stack[0] ?? 0
          x = bearing
          y = 0
          width = stack[1] ?? 0
          stack.length = 0
          break
        case 21:
          move(stack[0] ?? 0, stack[1] ?? 0)
          stack.length = 0
          break
        case 22:
          move(stack[0] ?? 0, 0)
          stack.length = 0
          break
        case 4:
          move(0, stack[0] ?? 0)
          stack.length = 0
          break
        case 5:
          line(stack[0] ?? 0, stack[1] ?? 0)
          stack.length = 0
          break
        case 6:
          line(stack[0] ?? 0, 0)
          stack.length = 0
          break
        case 7:
          line(0, stack[0] ?? 0)
          stack.length = 0
          break
        case 8:
          curve(stack[0] ?? 0, stack[1] ?? 0, stack[2] ?? 0, stack[3] ?? 0, stack[4] ?? 0, stack[5] ?? 0)
          stack.length = 0
          break
        case 30:
          curve(0, stack[0] ?? 0, stack[1] ?? 0, stack[2] ?? 0, stack[3] ?? 0, 0)
          stack.length = 0
          break
        case 31:
          curve(stack[0] ?? 0, 0, stack[1] ?? 0, stack[2] ?? 0, 0, stack[3] ?? 0)
          stack.length = 0
          break
        case 9: {
          // Closing a Type 1 path leaves the current point where it is
          path.close()
          path.x = x
          path.y = y
          stack.length = 0
          break
        }
        case 10: {
          const subroutine = subroutines.get(stack.pop() ?? -1)
          if (subroutine === undefined || depth >= maxDepth) return true
          if (run(subroutine, depth + 1)) return true
          break
        }
        case 11:
          return false
        case 14:
          return true
        case 12: {
          const escaped = code[at++]!
          if (escaped === 6) { // seac
            const [asb = 0, dx = 0, dy = 0, base = 0, accent = 0] = stack
            accented = { base, accent, dx: bearing - asb + dx, dy }
            return true
          }
          if (escaped === 7) { // sbw
            bearing = stack[0] ?? 0
            x = bearing
            y = stack[1] ?? 0
            width = stack[2] ?? 0
            stack.length = 0
          } else if (escaped === 12) { // div
            const b = stack.pop() ?? 1
            stack.push((stack.pop() ?? 0) / (b === 0 ? 1 : b))
          } else if (escaped === 16) { // callothersubr
            const which = stack.pop() ?? 0
            const count = Math.max(0, stack.pop() ?? 0)
            const args = stack.splice(Math.max(0, stack.length - count))
            postscript.length = 0
            if (which === 1) flex = []
            else if (which === 0 && flex !== undefined) {
              const p = flex
              flex = undefined
              // The first point is only the reference point of the flex
              if (p.length >= 14) {
                path.cubic(p[2]!, p[3]!, p[4]!, p[5]!, p[6]!, p[7]!)
                path.cubic(p[8]!, p[9]!, p[10]!, p[11]!, p[12]!, p[13]!)
              }
              postscript.push(args[2] ?? y, args[1] ?? x)
            } else if (which === 3) postscript.push(3)
            else if (which !== 2) { for (let i = args.length - 1; i >= 0; i--) postscript.push(args[i]!) }
          } else if (escaped === 17) stack.push(postscript.pop() ?? 0) // pop
          else if (escaped === 33) { // setcurrentpoint
            x = stack[0] ?? x
            y = stack[1] ?? y
            stack.length = 0
          } else stack.length = 0
          break
        }
        default:
          stack.length = 0
      }
    }
    return false
  }

  run(program, 0)
  return { path, width, accented }
}
