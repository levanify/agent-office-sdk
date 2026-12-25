import { some, type NonEmpty } from '@office/core'
import type { ErrorCode, Formula, Scalar } from '../model/cell.ts'
import { errorCodes } from '../model/cell.ts'
import { failures } from '../values/value.ts'
import { Unreadable, tokensIn, type SheetWords, type Token } from './formula-tokens.ts'
import { readTableWords, type TableWords } from './table-words.ts'

export type Comparing = '=' | '<>' | '<' | '>' | '<=' | '>='
export type Operator = '+' | '-' | '*' | '/' | '^' | '&' | Comparing
export type Tree =
  | { readonly kind: 'value'; readonly value: Scalar }
  | { readonly kind: 'omitted' }
  | { readonly kind: 'array'; readonly rows: readonly (readonly Scalar[])[] }
  | { readonly kind: 'group' | 'spilled' | 'single' | 'minus' | 'plus' | 'percent'; readonly of: Tree }
  | { readonly kind: 'reference'; readonly at: number }
  | { readonly kind: 'spot'; readonly sheet: SheetWords | undefined; readonly text: string }
  | { readonly kind: 'name'; readonly sheet: SheetWords | undefined; readonly name: string; readonly optional?: true }
  | { readonly kind: 'table'; readonly table: string; readonly words: TableWords }
  | { readonly kind: 'range' | 'intersection' | 'union'; readonly of: NonEmpty<Tree> }
  | { readonly kind: 'operation'; readonly first: Tree; readonly rest: NonEmpty<Operand> }
  | { readonly kind: 'call'; readonly name: string; readonly inputs: readonly Tree[] }
  | { readonly kind: 'apply'; readonly what: Tree; readonly inputs: readonly Tree[] }

export interface Operand {
  readonly by: Operator
  readonly right: Tree
}

const deepest = 64,
  deepestSigns = 256,
  mostInputs = 255
const levels = [['=', '<>', '<', '>', '<=', '>='], ['&'], ['+', '-'], ['*', '/'], ['^']] as const
export const errorNamed = (text: string): ErrorCode => errorCodes.find((c) => c === text) ?? '#NAME?'
export const tokensOf = (formula: Formula): readonly Token[] =>
  formula.parts.flatMap((p): readonly Token[] =>
    typeof p === 'string' ? tokensIn(p) : [{ kind: 'reference', reference: p }],
  )
export const isReadable = (formula: Formula): boolean => {
  try {
    tokensOf(formula)
    return true
  } catch (problem) {
    if (problem instanceof Unreadable) return false
    throw problem
  }
}
export const tokensRead = (formula: Formula): readonly Token[] => {
  try {
    return tokensOf(formula)
  } catch (problem) {
    if (problem instanceof Unreadable)
      return formula.parts.flatMap((p) => (typeof p === 'string' ? [] : [{ kind: 'reference', reference: p }]))
    throw problem
  }
}
const endsOperand = (t: Token | undefined): boolean =>
  t !== undefined &&
  (t.kind === 'reference' ||
    t.kind === 'spot' ||
    t.kind === 'table' ||
    t.kind === 'word' ||
    t.kind === 'error' ||
    (t.kind === 'mark' && (t.text === ')' || t.text === '#')))
const startsOperand = (t: Token | undefined): boolean =>
  t !== undefined &&
  (t.kind === 'reference' ||
    t.kind === 'spot' ||
    t.kind === 'table' ||
    t.kind === 'word' ||
    t.kind === 'error' ||
    (t.kind === 'mark' && t.text === '('))
const signs = [
  ['-', 'minus'],
  ['+', 'plus'],
  ['@', 'single'],
] as const
function joinedBy(kind: 'range' | 'intersection' | 'union', all: readonly Tree[]): Tree {
  const of = some(all)
  if (of === undefined) throw new Unreadable('Something is missing')
  return of.length === 1 ? of[0] : { kind, of }
}

class TreeReader {
  readonly #tokens: readonly Token[]
  #at = 0
  #references = 0
  #deep = 0
  #signs = 0
  constructor(tokens: readonly Token[]) {
    this.#tokens = tokens.filter(
      (t, i) => t.kind !== 'space' || (endsOperand(tokens[i - 1]) && startsOperand(tokens[i + 1])),
    )
  }
  whole(): Tree {
    const tree = this.#expression(true)
    if (this.#at < this.#tokens.length) throw new Unreadable(`This is not expected here: ${this.#shown()}`)
    return tree
  }
  #shown(): string {
    const t = this.#tokens[this.#at]
    return t === undefined ? 'the end' : t.kind === 'reference' ? 'a cell' : t.text
  }
  #is(text: string): boolean {
    const t = this.#tokens[this.#at]
    return t?.kind === 'mark' && t.text === text
  }
  #take(text: string): boolean {
    const found = this.#is(text)
    if (found) this.#at++
    return found
  }
  #must(text: string): void {
    if (!this.#take(text)) throw new Unreadable(`${text} is missing before ${this.#shown()}`)
  }
  #expression(unions: boolean): Tree {
    const all = [this.#level(0)]
    while (unions && this.#take(',')) all.push(this.#level(0))
    return joinedBy('union', all)
  }
  #level(at: number): Tree {
    const operators = levels[at]
    if (operators === undefined) return this.#percent()
    const first = this.#level(at + 1),
      rest: Operand[] = []
    for (;;) {
      const t = this.#tokens[this.#at],
        by = t?.kind === 'mark' ? operators.find((o) => o === t.text) : undefined
      if (by === undefined) {
        const all = some(rest)
        return all === undefined ? first : { kind: 'operation', first, rest: all }
      }
      this.#at++
      rest.push({ by, right: this.#level(at + 1) })
    }
  }
  #percent(): Tree {
    let tree = this.#signed(),
      signs = 0
    while (this.#take('%')) {
      tree = { kind: 'percent', of: tree }
      this.#notTooDeep(++signs)
    }
    return tree
  }
  #signed(): Tree {
    for (const [sign, kind] of signs) if (this.#take(sign)) return { kind, of: this.#inside(() => this.#signed()) }
    const all = [this.#ranged()]
    while (this.#tokens[this.#at]?.kind === 'space') {
      this.#at++
      all.push(this.#ranged())
    }
    return joinedBy('intersection', all)
  }
  #notTooDeep(signs: number): void {
    if (signs > deepestSigns) throw new Unreadable(`There can be ${deepestSigns} brackets and signs inside each other`)
  }
  #inside(read: () => Tree): Tree {
    this.#notTooDeep(++this.#signs)
    const tree = read()
    this.#signs--
    return tree
  }
  #ranged(): Tree {
    const all = [this.#finished()]
    while (this.#take(':')) all.push(this.#finished())
    return joinedBy('range', all)
  }
  #finished(): Tree {
    let tree = this.#operand()
    for (let signs = 0; ; this.#notTooDeep(++signs)) {
      if (this.#take('#')) tree = { kind: 'spilled', of: tree }
      else if (tree.kind !== 'value' && this.#take('(')) tree = { kind: 'apply', what: tree, inputs: this.#inputs() }
      else return tree
    }
  }
  #inputs(): readonly Tree[] {
    if (++this.#deep > deepest) throw new Unreadable(`Excel allows ${deepest} functions inside each other`)
    const inputs: Tree[] = []
    if (!this.#take(')')) {
      do inputs.push(this.#is(',') || this.#is(')') ? { kind: 'omitted' } : this.#expression(false))
      while (this.#take(','))
      this.#must(')')
    }
    this.#deep--
    if (inputs.length > mostInputs) throw new Unreadable(`Excel allows ${mostInputs} inputs in a function`)
    return inputs
  }
  #operand(): Tree {
    const t = this.#tokens[this.#at++]
    switch (t?.kind) {
      case 'number':
        return { kind: 'value', value: numberInToken(t.text) }
      case 'string':
        return { kind: 'value', value: textIn(t.text) }
      case 'error':
        return { kind: 'value', value: { error: errorNamed(t.text) } }
      case 'reference':
        return { kind: 'reference', at: this.#references++ }
      case 'spot':
        return { kind: 'spot', sheet: t.sheet, text: t.text }
      case 'table':
        return { kind: 'table', table: t.table, words: readTableWords(t.text) }
      case 'word':
        if (t.called) {
          this.#must('(')
          const read = this.#inputs(),
            inputs = t.text === 'LAMBDA' ? read.map((one, i) => (i < read.length - 1 ? parameter(one) : one)) : read
          return t.sheet === undefined
            ? { kind: 'call', name: t.text, inputs }
            : { kind: 'apply', what: { kind: 'name', sheet: t.sheet, name: t.text }, inputs }
        }
        return t.sheet === undefined && (t.text === 'TRUE' || t.text === 'FALSE')
          ? { kind: 'value', value: t.text === 'TRUE' }
          : { kind: 'name', sheet: t.sheet, name: t.text }
      case 'mark':
        if (t.text === '(') {
          const of = this.#inside(() => this.#expression(true))
          this.#must(')')
          return { kind: 'group', of }
        }
        if (t.text === '{') return this.#array()
        break
      case 'space':
      case undefined:
    }
    this.#at--
    throw new Unreadable(`Something is missing before ${this.#shown()}`)
  }
  #array(): Tree {
    const rows: Scalar[][] = [[]]
    for (;;) {
      rows.at(-1)?.push(this.#constant())
      if (this.#take('}')) break
      if (this.#take(';')) rows.push([])
      else this.#must(',')
    }
    if (rows.some((r) => r.length !== rows[0]?.length))
      throw new Unreadable('Every row between { and } needs the same number of values')
    return { kind: 'array', rows }
  }
  #constant(): Scalar {
    const minus = this.#take('-'),
      signed = minus || this.#take('+'),
      t = this.#tokens[this.#at++]
    if (t?.kind === 'number') return numberInToken(t.text, minus)
    if (!signed && t?.kind === 'string') return textIn(t.text)
    if (!signed && t?.kind === 'error') return { error: errorNamed(t.text) }
    if (!signed && t?.kind === 'word' && (t.text === 'TRUE' || t.text === 'FALSE')) return t.text === 'TRUE'
    throw new Unreadable('Only numbers, text, TRUE, FALSE and errors can stand between { and }')
  }
}
const parameter = (tree: Tree): Tree =>
  tree.kind === 'table' &&
  tree.table === '' &&
  tree.words.rows.length === 0 &&
  tree.words.from !== undefined &&
  tree.words.from === tree.words.to
    ? { kind: 'name', sheet: undefined, name: tree.words.from, optional: true }
    : tree
function numberInToken(text: string, minus = false): Scalar {
  const value = Number(text)
  if (!Number.isFinite(value)) return failures.number
  return minus ? -value : value
}
const textIn = (quoted: string): string => quoted.slice(1, -1).replaceAll('""', '"')
export const treeFrom = (tokens: readonly Token[]): Tree => new TreeReader(tokens).whole()
