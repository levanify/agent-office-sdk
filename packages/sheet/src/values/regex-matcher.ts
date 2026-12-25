import { exactly, inAnyCase, isLineBreak, isWordPart } from './regex-characters.ts'
import { BadPattern, type Assertion, type Pattern, type ReadPattern } from './regex-parts.ts'

type Next = (at: number) => number
type Step = (at: number, next: Next) => number
export interface Found {
  readonly from: number
  readonly to: number
  readonly groups: readonly (readonly [from: number, to: number] | undefined)[]
}
const none = -1,
  deepest = 1_500
export class Matcher {
  readonly #letters: readonly number[]
  readonly #read: ReadPattern
  readonly #spend: (work: number) => void
  readonly #step: Step
  #groups: (readonly [number, number] | undefined)[] = []
  #deep = 0
  constructor(read: ReadPattern, text: string, spend: (work: number) => void) {
    this.#read = read
    this.#spend = spend
    this.#letters = Array.from(text, (c) => c.codePointAt(0) ?? 0)
    this.#step = this.#made(read.of, true)
  }
  text(from: number, to: number): string {
    let text = ''
    for (let i = from; i < to; i++) text += String.fromCodePoint(this.#letters[i] ?? 0)
    return text
  }
  get length(): number {
    return this.#letters.length
  }
  find(start: number): Found | undefined {
    for (let from = start; from <= this.#letters.length; from++) {
      this.#groups = Array.from({ length: this.#read.groups + 1 }, () => undefined)
      this.#deep = 0
      const to = this.#step(from, (at) => at)
      if (to !== none) return { from, to, groups: this.#groups }
    }
    return undefined
  }
  all(most = Infinity): readonly Found[] {
    const found: Found[] = []
    let at = 0
    while (found.length < most) {
      const one = this.find(at)
      if (one === undefined) break
      found.push(one)
      at = one.to > one.from ? one.to : one.to + 1
      if (at > this.#letters.length) break
    }
    return found
  }
  #inside(run: () => number): number {
    if (++this.#deep > deepest) throw new BadPattern('The pattern needs too many steps inside each other')
    const at = run()
    this.#deep--
    return at
  }
  #made(pattern: Pattern, ahead: boolean): Step {
    switch (pattern.kind) {
      case 'one':
        return (at, next) => {
          this.#spend(1)
          const code = this.#letters[ahead ? at : at - 1]
          return code !== undefined && pattern.test(code) ? next(ahead ? at + 1 : at - 1) : none
        }
      case 'all': {
        const steps = pattern.of.map((one) => this.#made(one, ahead))
        if (!ahead) steps.reverse()
        const from = (i: number, at: number, next: Next): number => {
          const step = steps[i]
          return step === undefined ? next(at) : step(at, (to) => from(i + 1, to, next))
        }
        return (at, next) => from(0, at, next)
      }
      case 'either': {
        const steps = pattern.of.map((one) => this.#made(one, ahead))
        return (at, next) => {
          for (const step of steps) {
            const to = step(at, next)
            if (to !== none) return to
          }
          return none
        }
      }
      case 'group': {
        const step = this.#made(pattern.of, ahead)
        return (at, next) =>
          step(at, (to) => {
            const before = this.#groups[pattern.at]
            this.#groups[pattern.at] = ahead ? [at, to] : [to, at]
            const end = next(to)
            if (end === none) this.#groups[pattern.at] = before
            return end
          })
      }
      case 'place':
        return (at, next) => (this.#stands(pattern.at, at) ? next(at) : none)
      case 'look': {
        const step = this.#made(pattern.of, pattern.ahead)
        return (at, next) => {
          const before = [...this.#groups],
            seen = step(at, (to) => to) !== none
          if (seen !== pattern.wanted) {
            this.#groups = before
            return none
          }
          if (!pattern.wanted) this.#groups = before
          const end = next(at)
          if (end === none) this.#groups = before
          return end
        }
      }
      case 'whole': {
        const step = this.#made(pattern.of, ahead)
        return (at, next) => {
          const before = [...this.#groups],
            to = step(at, (end) => end),
            end = to === none ? none : next(to)
          if (end === none) this.#groups = before
          return end
        }
      }
      case 'same':
        return this.#same(pattern, ahead)
      case 'again':
        return pattern.mode === 'possessive'
          ? this.#made({ kind: 'whole', of: { ...pattern, mode: 'greedy' } }, ahead)
          : pattern.of.kind === 'one'
            ? this.#manyOfOne(pattern, pattern.of.test, ahead)
            : this.#many(pattern, ahead)
    }
  }
  #same({ at: wanted, anyCase }: Pattern & { readonly kind: 'same' }, ahead: boolean): Step {
    return (at, next) => {
      const group = this.#groups[typeof wanted === 'number' ? wanted : (this.#read.names.get(wanted) ?? 0)]
      if (group === undefined) return none
      const length = group[1] - group[0],
        start = ahead ? at : at - length
      this.#spend(length)
      for (let i = 0; i < length; i++) {
        const code = this.#letters[group[0] + i],
          found = this.#letters[start + i]
        if (code === undefined || found === undefined) return none
        if (code !== found && !(anyCase && inAnyCase(exactly(code))(found))) return none
      }
      return next(ahead ? at + length : start)
    }
  }
  #manyOfOne(
    { least, most, mode }: Pattern & { readonly kind: 'again' },
    test: (code: number) => boolean,
    ahead: boolean,
  ): Step {
    const way = ahead ? 1 : -1,
      fits = (at: number): boolean => {
        this.#spend(1)
        const code = this.#letters[ahead ? at : at - 1]
        return code !== undefined && test(code)
      }
    return (at, next) => {
      let count = 0
      const wanted = mode === 'greedy' ? most : least
      while (count < wanted && fits(at + count * way)) count++
      if (count < least) return none
      for (;;) {
        const to = next(at + count * way)
        if (to !== none) return to
        if (mode === 'greedy') {
          if (count === least) return none
          count--
        } else {
          if (count === most || !fits(at + count * way)) return none
          count++
        }
      }
    }
  }
  #many({ of, least, most, mode }: Pattern & { readonly kind: 'again' }, ahead: boolean): Step {
    const step = this.#made(of, ahead),
      from = (count: number, at: number, next: Next): number =>
        this.#inside(() => {
          this.#spend(1)
          const more = (): number =>
            count >= most ? none : step(at, (to) => (to === at && count >= least ? none : from(count + 1, to, next)))
          if (count < least) return more()
          if (mode === 'greedy') {
            const to = more()
            return to === none ? next(at) : to
          }
          const to = next(at)
          return to === none ? more() : to
        })
    return (at, next) => from(0, at, next)
  }
  #stands(place: Assertion, at: number): boolean {
    const letters = this.#letters,
      before = letters[at - 1],
      after = letters[at]
    switch (place) {
      case 'text start':
        return at === 0
      case 'text end':
        return at === letters.length
      case 'last line end':
        return at === letters.length || (at === letters.length - 1 && after !== undefined && isLineBreak(after))
      case 'line start':
        return before === undefined || (isLineBreak(before) && at < letters.length)
      case 'line end':
        return after === undefined || isLineBreak(after)
      case 'edge':
      case 'no edge': {
        const edge = (before !== undefined && isWordPart(before)) !== (after !== undefined && isWordPart(after))
        return edge === (place === 'edge')
      }
    }
  }
}
