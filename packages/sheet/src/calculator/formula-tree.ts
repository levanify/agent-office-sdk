import type { ErrorCode, Formula, Scalar } from '../model/cell.ts'
import { errorCodes } from '../model/cell.ts'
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
  | { readonly kind: 'name'; readonly sheet: SheetWords | undefined; readonly name: string }
  | { readonly kind: 'table'; readonly table: string; readonly words: TableWords }
  | { readonly kind: 'range' | 'intersection' | 'union'; readonly left: Tree; readonly right: Tree }
  | { readonly kind: 'operation'; readonly by: Operator; readonly left: Tree; readonly right: Tree }
  | { readonly kind: 'call'; readonly name: string; readonly inputs: readonly Tree[] }
  | { readonly kind: 'apply'; readonly what: Tree; readonly inputs: readonly Tree[] }

const deepest = 64, mostInputs = 255
const levels = [['=', '<>', '<', '>', '<=', '>='], ['&'], ['+', '-'], ['*', '/'], ['^']] as const
export const errorNamed = (text: string): ErrorCode => errorCodes.find((c) => c === text) ?? '#NAME?'
export const tokensOf = (formula: Formula): readonly Token[] => formula.parts.flatMap((p): readonly Token[] => typeof p === 'string' ? tokensIn(p) : [{ kind: 'reference', reference: p }])
export const isReadable = (formula: Formula): boolean => { try { tokensOf(formula); return true } catch (problem) { if (problem instanceof Unreadable) return false; throw problem } }
export const tokensRead = (formula: Formula): readonly Token[] => { try { return tokensOf(formula) } catch (problem) { if (problem instanceof Unreadable) return formula.parts.flatMap((p) => (typeof p === 'string' ? [] : [{ kind: 'reference', reference: p }])); throw problem } }
const endsOperand = (t: Token | undefined): boolean => t !== undefined && (t.kind === 'reference' || t.kind === 'spot' || t.kind === 'table' || t.kind === 'word' || t.kind === 'error' || t.kind === 'mark' && (t.text === ')' || t.text === '#'))
const startsOperand = (t: Token | undefined): boolean => t !== undefined && (t.kind === 'reference' || t.kind === 'spot' || t.kind === 'table' || t.kind === 'word' || t.kind === 'error' || t.kind === 'mark' && t.text === '(')

class TreeReader {
  readonly #tokens: readonly Token[]
  #at = 0
  #references = 0
  #deep = 0
  constructor(tokens: readonly Token[]) {
    this.#tokens = tokens.filter((t, i) => t.kind !== 'space' || endsOperand(tokens[i - 1]) && startsOperand(tokens[i + 1]))
  }
  whole(): Tree {
    const tree = this.#expression(true)
    if (this.#at < this.#tokens.length) throw new Unreadable(`This is not expected here: ${this.#shown()}`)
    return tree
  }
  #shown(): string { const t = this.#tokens[this.#at]; return t === undefined ? 'the end' : t.kind === 'reference' ? 'a cell' : t.text }
  #is(text: string): boolean { const t = this.#tokens[this.#at]; return t?.kind === 'mark' && t.text === text }
  #take(text: string): boolean { const found = this.#is(text); if (found) this.#at++; return found }
  #must(text: string): void { if (!this.#take(text)) throw new Unreadable(`${text} is missing before ${this.#shown()}`) }
  #expression(unions: boolean): Tree {
    let left = this.#level(0)
    while (unions && this.#take(',')) left = { kind: 'union', left, right: this.#level(0) }
    return left
  }
  #level(at: number): Tree {
    const operators = levels[at]
    if (operators === undefined) return this.#percent()
    let left = this.#level(at + 1)
    for (;;) {
      const t = this.#tokens[this.#at], by = t?.kind === 'mark' ? operators.find((o) => o === t.text) : undefined
      if (by === undefined) return left
      this.#at++
      left = { kind: 'operation', by, left, right: this.#level(at + 1) }
    }
  }
  #percent(): Tree {
    let tree = this.#signed()
    while (this.#take('%')) tree = { kind: 'percent', of: tree }
    return tree
  }
  #signed(): Tree {
    if (this.#take('-')) return { kind: 'minus', of: this.#signed() }
    if (this.#take('+')) return { kind: 'plus', of: this.#signed() }
    if (this.#take('@')) return { kind: 'single', of: this.#signed() }
    let left = this.#ranged()
    while (this.#tokens[this.#at]?.kind === 'space') { this.#at++; left = { kind: 'intersection', left, right: this.#ranged() } }
    return left
  }
  #ranged(): Tree {
    let left = this.#finished()
    while (this.#take(':')) left = { kind: 'range', left, right: this.#finished() }
    return left
  }
  #finished(): Tree {
    let tree = this.#operand()
    for (;;) {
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
      case 'number': return { kind: 'value', value: Number(t.text) }
      case 'string': return { kind: 'value', value: textIn(t.text) }
      case 'error': return { kind: 'value', value: { error: errorNamed(t.text) } }
      case 'reference': return { kind: 'reference', at: this.#references++ }
      case 'spot': return { kind: 'spot', sheet: t.sheet, text: t.text }
      case 'table': return { kind: 'table', table: t.table, words: readTableWords(t.text) }
      case 'word':
        if (t.called) { this.#must('('); return { kind: 'call', name: t.sheet === undefined ? t.text : `${t.sheet.first}!${t.text}`, inputs: this.#inputs() } }
        return t.sheet === undefined && (t.text === 'TRUE' || t.text === 'FALSE') ? { kind: 'value', value: t.text === 'TRUE' } : { kind: 'name', sheet: t.sheet, name: t.text }
      case 'mark':
        if (t.text === '(') { const of = this.#expression(true); this.#must(')'); return { kind: 'group', of } }
        if (t.text === '{') return this.#array()
        break
      case 'space': case undefined:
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
    if (rows.some((r) => r.length !== rows[0]?.length)) throw new Unreadable('Every row between { and } needs the same number of values')
    return { kind: 'array', rows }
  }
  #constant(): Scalar {
    const minus = this.#take('-'), signed = minus || this.#take('+'), t = this.#tokens[this.#at++]
    if (t?.kind === 'number') return minus ? -Number(t.text) : Number(t.text)
    if (!signed && t?.kind === 'string') return textIn(t.text)
    if (!signed && t?.kind === 'error') return { error: errorNamed(t.text) }
    if (!signed && t?.kind === 'word' && (t.text === 'TRUE' || t.text === 'FALSE')) return t.text === 'TRUE'
    throw new Unreadable('Only numbers, text, TRUE, FALSE and errors can stand between { and }')
  }
}
const textIn = (quoted: string): string => quoted.slice(1, -1).replaceAll('""', '"')
export const treeFrom = (tokens: readonly Token[]): Tree => new TreeReader(tokens).whole()
