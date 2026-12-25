import {
  anyOf,
  anything,
  exactly,
  inAnyCase,
  namedCharacters,
  not,
  notLineBreak,
  property,
  range,
  shorthand,
} from './regex-characters.ts'
import { BadPattern, type Assertion, type CharacterTest, type Pattern, type ReadPattern } from './regex-parts.ts'

interface Flags {
  readonly anyCase: boolean
  readonly dotAll: boolean
  readonly lines: boolean
  readonly spaced: boolean
}
const deepest = 100,
  mostTimes = 65_535,
  controls: Readonly<Record<string, number>> = { n: 10, r: 13, t: 9, f: 12, e: 27, a: 7 },
  places: Readonly<Record<string, Assertion>> = {
    A: 'text start',
    z: 'text end',
    Z: 'last line end',
    b: 'edge',
    B: 'no edge',
  }

class PatternReader {
  readonly #text: readonly string[]
  readonly #names = new Map<string, number>()
  readonly #asked: (number | string)[] = []
  #at = 0
  #groups = 0
  #deep = 0
  constructor(text: string) {
    this.#text = Array.from(text)
  }
  whole(flags: Flags): ReadPattern {
    const of = this.#either(flags)
    if (this.#at < this.#text.length) throw new BadPattern('A bracket ) has no partner')
    for (const asked of this.#asked)
      if (typeof asked === 'number' ? asked > this.#groups : !this.#names.has(asked))
        throw new BadPattern(`There is no group ${asked}`)
    return { of, groups: this.#groups, names: this.#names }
  }
  #is(text: string): boolean {
    return Array.from(text).every((c, i) => this.#text[this.#at + i] === c)
  }
  #take(text: string): boolean {
    if (!this.#is(text)) return false
    this.#at += Array.from(text).length
    return true
  }
  #next(): string {
    const c = this.#text[this.#at++]
    if (c === undefined) throw new BadPattern('The pattern stops too early')
    return c
  }
  #until(end: string): string {
    let found = ''
    while (!this.#take(end)) found += this.#next()
    return found
  }
  #either(given: Flags): Pattern {
    if (++this.#deep > deepest) throw new BadPattern('The pattern has too many brackets inside each other')
    const choices: Pattern[] = []
    let flags = given,
      line: Pattern[] = []
    for (;;) {
      if (this.#at >= this.#text.length || this.#is(')')) break
      if (this.#take('|')) {
        choices.push({ kind: 'all', of: line })
        line = []
        continue
      }
      const set = this.#flagsSet(flags)
      if (set !== undefined) {
        flags = set
        continue
      }
      const piece = this.#piece(flags)
      if (piece !== undefined) line.push(piece)
    }
    this.#deep--
    const last: Pattern = { kind: 'all', of: line }
    return choices.length === 0 ? last : { kind: 'either', of: [...choices, last] }
  }
  #flagsSet(flags: Flags): Flags | undefined {
    const from = this.#at
    if (!this.#take('(?')) return undefined
    const set = this.#flags(flags)
    if (set !== undefined && this.#take(')')) return set
    this.#at = from
    return undefined
  }
  #flags(flags: Flags): Flags | undefined {
    let on = true,
      now = flags
    for (;;) {
      if (this.#is(')') || this.#is(':')) return now
      if (this.#take('-')) on = false
      else if (this.#take('i')) now = { ...now, anyCase: on }
      else if (this.#take('s')) now = { ...now, dotAll: on }
      else if (this.#take('m')) now = { ...now, lines: on }
      else if (this.#take('x')) now = { ...now, spaced: on }
      else return undefined
    }
  }
  #piece(flags: Flags): Pattern | undefined {
    if (flags.spaced) {
      if (this.#take('#')) {
        while (this.#at < this.#text.length && !this.#take('\n')) this.#at++
        return undefined
      }
      if (/^\s$/.test(this.#text[this.#at] ?? '')) {
        this.#at++
        return undefined
      }
    }
    if (this.#take('(?#')) {
      this.#until(')')
      return undefined
    }
    return this.#repeated(this.#atom(flags))
  }
  #repeated(first: Pattern): Pattern {
    let of = first
    for (;;) {
      const times = this.#times()
      if (times === undefined) return of
      if (of.kind === 'place') throw new BadPattern('A place in the text cannot repeat')
      const [least, most] = times
      if (least > most || least > mostTimes || (most !== Infinity && most > mostTimes))
        throw new BadPattern('The number of times is out of order or too large')
      of = {
        kind: 'again',
        of,
        least,
        most,
        mode: this.#take('?') ? 'lazy' : this.#take('+') ? 'possessive' : 'greedy',
      }
    }
  }
  #times(): readonly [number, number] | undefined {
    if (this.#take('*')) return [0, Infinity]
    if (this.#take('+')) return [1, Infinity]
    if (this.#take('?')) return [0, 1]
    if (!this.#is('{')) return undefined
    const said = /^\{(\d*)(,?)(\d*)\}/.exec(this.#text.slice(this.#at, this.#at + 16).join(''))
    if (said === null) return undefined
    const [all, least = '', comma = '', most = ''] = said
    if (least === '' && most === '') return undefined
    this.#at += all.length
    return [Number(least), comma === '' ? Number(least) : most === '' ? Infinity : Number(most)]
  }
  #one(test: CharacterTest, flags: Flags): Pattern {
    return { kind: 'one', test: flags.anyCase ? inAnyCase(test) : test }
  }
  #atom(flags: Flags): Pattern {
    const c = this.#next()
    switch (c) {
      case '(':
        return this.#group(flags)
      case '[':
        return this.#set(flags)
      case '.':
        return { kind: 'one', test: flags.dotAll ? anything : notLineBreak }
      case '^':
        return { kind: 'place', at: flags.lines ? 'line start' : 'text start' }
      case '$':
        return { kind: 'place', at: flags.lines ? 'line end' : 'last line end' }
      case '\\':
        return this.#escaped(flags)
      case '*':
      case '+':
      case '?':
        throw new BadPattern(`There is nothing for ${c} to repeat`)
    }
    return this.#one(exactly(c.codePointAt(0) ?? 0), flags)
  }
  #group(flags: Flags): Pattern {
    let kind: 'counted' | 'plain' | 'whole' | { readonly ahead: boolean; readonly wanted: boolean } = 'counted',
      inside = flags
    if (this.#take('?')) {
      if (this.#take('=')) kind = { ahead: true, wanted: true }
      else if (this.#take('!')) kind = { ahead: true, wanted: false }
      else if (this.#take('<=')) kind = { ahead: false, wanted: true }
      else if (this.#take('<!')) kind = { ahead: false, wanted: false }
      else if (this.#take('>')) kind = 'whole'
      else if (this.#take('P<') || this.#take('<')) this.#names.set(this.#name('>'), this.#groups + 1)
      else if (this.#take("'")) this.#names.set(this.#name("'"), this.#groups + 1)
      else {
        const set = this.#flags(flags)
        if (set === undefined || !this.#take(':')) throw new BadPattern('This kind of group is not known')
        kind = 'plain'
        inside = set
      }
    }
    const at = kind === 'counted' ? ++this.#groups : 0,
      of = this.#either(inside)
    if (!this.#take(')')) throw new BadPattern('A bracket ( is not closed')
    if (kind === 'counted') return { kind: 'group', at, of }
    if (kind === 'plain') return of
    return kind === 'whole' ? { kind: 'whole', of } : { kind: 'look', ...kind, of }
  }
  #name(end: string): string {
    const name = this.#until(end)
    if (!/^[A-Za-z_]\w{0,31}$/.test(name) || this.#names.has(name))
      throw new BadPattern('A group needs a name of its own')
    return name
  }
  #escaped(flags: Flags): Pattern {
    const c = this.#text[this.#at] ?? '',
      place = Object.hasOwn(places, c) ? places[c] : undefined
    if (place !== undefined) {
      this.#at++
      return { kind: 'place', at: place }
    }
    if (/[1-9]/.test(c)) {
      let digits = ''
      while (/^\d$/.test(this.#text[this.#at] ?? '')) digits += this.#next()
      return this.#same(Number(digits), flags)
    }
    if (this.#take('k')) {
      const open = this.#next(),
        end = open === '{' ? '}' : open === '<' ? '>' : open === "'" ? "'" : undefined
      if (end === undefined) throw new BadPattern('A group needs a name after \\k')
      return this.#same(this.#until(end), flags)
    }
    if (this.#take('Q')) {
      const said = this.#until('\\E')
      return { kind: 'all', of: Array.from(said, (one) => this.#one(exactly(one.codePointAt(0) ?? 0), flags)) }
    }
    if (this.#take('R'))
      return { kind: 'either', of: [this.#newLine(), { kind: 'one', test: shorthand('v') ?? anything }] }
    const test = this.#escape()
    return this.#one(typeof test === 'number' ? exactly(test) : test, flags)
  }
  #newLine(): Pattern {
    return { kind: 'all', of: [13, 10].map((code) => ({ kind: 'one', test: exactly(code) })) }
  }
  #same(at: number | string, flags: Flags): Pattern {
    this.#asked.push(at)
    return { kind: 'same', at, anyCase: flags.anyCase }
  }
  #escape(): CharacterTest | number {
    const c = this.#next(),
      kind = shorthand(c)
    if (kind !== undefined) return kind
    if (c === 'p' || c === 'P') {
      const name = this.#take('{') ? this.#until('}') : this.#next(),
        test = property(name)
      return c === 'P' ? not(test) : test
    }
    if (Object.hasOwn(controls, c)) return controls[c] ?? 0
    if (c === 'x') {
      const digits = this.#take('{') ? this.#until('}') : this.#hex()
      const code = digits === '' ? 0 : Number.parseInt(digits, 16)
      if (!/^[\dA-Fa-f]*$/.test(digits) || code > 0x10_ffff) throw new BadPattern('This is not a character code')
      return code
    }
    if (c === '0') return 0
    if (/^[A-Za-z]$/.test(c)) throw new BadPattern(`\\${c} is not known`)
    return c.codePointAt(0) ?? 0
  }
  #hex(): string {
    let digits = ''
    while (digits.length < 2 && /^[\dA-Fa-f]$/.test(this.#text[this.#at] ?? '')) digits += this.#next()
    return digits
  }
  #set(flags: Flags): Pattern {
    const opposite = this.#take('^'),
      tests: CharacterTest[] = []
    let first = true
    while (first || !this.#take(']')) {
      first = false
      const from = this.#member()
      if (typeof from !== 'number' || !this.#is('-') || this.#text[this.#at + 1] === ']') {
        tests.push(typeof from === 'number' ? exactly(from) : from)
        continue
      }
      this.#at++
      const to = this.#member()
      if (typeof to !== 'number') throw new BadPattern('A range of characters needs a last character')
      tests.push(range(from, to))
    }
    const test = flags.anyCase ? inAnyCase(anyOf(tests)) : anyOf(tests)
    return { kind: 'one', test: opposite ? not(test) : test }
  }
  #member(): CharacterTest | number {
    if (this.#take('[:')) return namedCharacters(this.#until(':]'))
    if (!this.#take('\\')) return this.#next().codePointAt(0) ?? 0
    return this.#take('b') ? 8 : this.#escape()
  }
}
export const readPattern = (text: string, anyCase: boolean): ReadPattern =>
  new PatternReader(text).whole({ anyCase, dotAll: false, lines: false, spaced: false })
