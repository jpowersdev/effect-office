/**
 * Splits text into the longest pieces that a grammar has a rule for, as the syllables of scripts
 * whose glyphs change places are described.
 *
 * A grammar is written as patterns over the categories of characters, one part to a line, with
 * `|`, `*`, `+`, `?` and parentheses. It becomes a state machine whose states are worked out the
 * first time that text gets to them.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Str from "effect/String"

type Pattern =
  | { readonly kind: "category"; readonly category: number }
  | { readonly kind: "sequence" | "choice"; readonly patterns: ReadonlyArray<Pattern> }
  | { readonly kind: "repeat"; readonly pattern: Pattern; readonly sign: string }

const parse = (text: string, named: (name: string) => Pattern): Pattern => {
  const tokens = Array.from(Str.matchAll(/\w+|[()|*+?]/g)(text), ([token]) => token)
  let at = 0
  const choice = (): Pattern => {
    const patterns = [sequence()]
    while (tokens[at] === "|") {
      at++
      patterns.push(sequence())
    }
    return patterns.length === 1 ? patterns[0]! : { kind: "choice", patterns }
  }
  const sequence = (): Pattern => {
    const patterns: Array<Pattern> = []
    while (at < tokens.length && tokens[at] !== "|" && tokens[at] !== ")") {
      let pattern: Pattern
      if (tokens[at] === "(") {
        at++
        pattern = choice()
      } else pattern = named(tokens[at]!)
      at++
      for (; tokens[at] === "*" || tokens[at] === "+" || tokens[at] === "?"; at++) {
        pattern = { kind: "repeat", pattern, sign: tokens[at]! }
      }
      patterns.push(pattern)
    }
    return { kind: "sequence", patterns }
  }
  return choice()
}

/** The places in the patterns that text can have got to, and where each category leads from there. */
class State {
  readonly places: ReadonlyArray<number>
  /** The first rule that the text so far satisfies, or -1. */
  readonly rule: number
  readonly next: Array<State | null | undefined> = []
  constructor(places: ReadonlyArray<number>, rule: number) {
    this.places = places
    this.rule = rule
  }
}

export interface Piece {
  /** The index of the rule, or -1 for a character that starts none. */
  readonly rule: number
  readonly end: number
}

export class Grammar {
  // From each place, where a category leads and which places are as good as this one
  private readonly moves: Array<{ readonly category: number; readonly to: number } | undefined> = []
  private readonly same: Array<Array<number>> = []
  private readonly rules = new Map<number, number>()
  private readonly states = new Map<string, State>()
  private readonly first: State

  /** Reads the parts of a grammar, of which those named in `rules` make pieces. */
  constructor(categories: Readonly<Record<string, number>>, text: string, rules: ReadonlyArray<string>) {
    const parts = new Map<string, Pattern>()
    const named = (name: string): Pattern => {
      const category = categories[name]
      return category === undefined ? parts.get(name)! : { kind: "category", category }
    }
    for (const [, name, pattern] of Str.matchAll(/^\s*(\w+) = (.+)$/gm)(text)) {
      parts.set(name!, parse(pattern!, named))
    }
    const start = this.place()
    Arr.forEach(rules, (name, rule) => {
      const from = this.place()
      this.same[start]!.push(from)
      this.rules.set(this.build(parts.get(name)!, from), rule)
    })
    this.first = this.stateOf([start])
  }
  private place(): number {
    this.moves.push(undefined)
    return this.same.push([]) - 1
  }
  /** Adds the places of a pattern that starts at one, and answers where it ends. */
  private build(pattern: Pattern, from: number): number {
    switch (pattern.kind) {
      case "category": {
        const to = this.place()
        // Each pattern starts at a place of its own, so that nothing else leads from there
        this.moves[from] = { category: pattern.category, to }
        return to
      }
      case "sequence": {
        let at = from
        for (const part of pattern.patterns) {
          const start = this.place()
          this.same[at]!.push(start)
          at = this.build(part, start)
        }
        return at
      }
      case "choice": {
        const end = this.place()
        for (const part of pattern.patterns) {
          const start = this.place()
          this.same[from]!.push(start)
          this.same[this.build(part, start)]!.push(end)
        }
        return end
      }
      case "repeat": {
        const start = this.place()
        const end = this.place()
        this.same[from]!.push(start)
        if (pattern.sign !== "+") this.same[from]!.push(end)
        const last = this.build(pattern.pattern, start)
        this.same[last]!.push(end)
        if (pattern.sign !== "?") this.same[last]!.push(start)
        return end
      }
    }
  }
  private stateOf(from: ReadonlyArray<number>): State {
    const reached = new Set(from)
    // Places found on the way are visited too
    for (const place of reached) for (const other of this.same[place]!) reached.add(other)
    let rule = -1
    const places: Array<number> = []
    for (const place of reached) {
      const own = this.rules.get(place)
      if (own !== undefined) rule = rule < 0 ? own : Math.min(rule, own)
      if (this.moves[place] !== undefined) places.push(place)
    }
    places.sort(Num.Order)
    const key = `${rule} ${Arr.join(Arr.map(places, String), ",")}`
    let state = this.states.get(key)
    if (state === undefined) this.states.set(key, state = new State(places, rule))
    return state
  }
  private step(state: State, category: number): State | null {
    const known = state.next[category]
    if (known !== undefined) return known
    const reached: Array<number> = []
    for (const place of state.places) {
      const move = this.moves[place]!
      if (move.category === category) reached.push(move.to)
    }
    return state.next[category] = reached.length === 0 ? null : this.stateOf(reached)
  }
  /** The longest piece from `start`. */
  next(categories: ReadonlyArray<number>, start: number): Piece {
    let state: State | null = this.first
    let rule = -1
    let end = start + 1
    for (let i = start; i < categories.length;) {
      state = this.step(state, categories[i]!)
      if (state === null) break
      i++
      if (state.rule >= 0) {
        rule = state.rule
        end = i
      }
    }
    return { rule, end }
  }
}
