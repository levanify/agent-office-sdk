import { addAll } from '../model/extremes.ts'
import type { Place } from '@office/core'
import { calculatorOf } from '../calculator/calculate.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import type { Token } from '../calculator/formula-tokens.ts'
import { tokensRead } from '../calculator/formula-tree.ts'
import { functionNamed } from '../calculator/function-list.ts'
import { localWords, makesWords } from '../calculator/local-words.ts'
import { tableBox } from '../calculator/table-box.ts'
import { readTableWords, wholeTable, type TableWords } from '../calculator/table-words.ts'
import { precedents } from '../calculator/trace.ts'
import { areaIn } from '../model/boxes.ts'
import type { Formula, Reference } from '../model/cell.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import type { Home, Reached } from '../model/kept-reach.ts'
import { placeOfDefined, placeOfTable } from '../model/place.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { DefinedName, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { onOther } from './follow.ts'

export type RestsOn = 'nothing' | 'lines' | 'results'
const adders = /\b(SUM|SUMIFS?|SUMPRODUCT|SUBTOTAL|AGGREGATE)\(/i,
  adder = /^(SUM|SUMIFS?|SUMPRODUCT|SUBTOTAL|AGGREGATE)$/i,
  deepest = 8,
  mostTexts = 5_000
function freeWords(tokens: readonly Token[]): readonly Token[] {
  const local = localWords(tokens)
  return tokens.filter((t, i) => t.kind !== 'space' && !(t.kind === 'word' && local[i]?.isLocal === true))
}

const spills = (after: Word | undefined): boolean => after?.kind === 'mark' && after.text === '#'
type Word = Exclude<Token, { readonly kind: 'reference' }> | { readonly kind: 'place'; readonly at: number }
interface Words {
  readonly adds: boolean
  readonly every: boolean
  readonly tokens: readonly Word[]
}

export class Reach {
  readonly #book: WorkbookReader
  readonly #names = new Map<string, DefinedName[]>()
  readonly #tables = new Map<string, { readonly sheet: SheetReader; readonly table: Table }>()
  readonly #adding = new Set<string>()
  readonly #words = new Map<string, Words>()
  #restsOn: RestsOn = 'nothing'
  constructor(book: WorkbookReader) {
    this.#book = book
    for (const name of book.names) {
      const key = name.name.toLowerCase(),
        list = this.#names.get(key)
      if (list === undefined) this.#names.set(key, [name])
      else list.push(name)
    }
    for (let before = -1; before < this.#adding.size;) {
      before = this.#adding.size
      for (const name of book.names) if (this.#adds(loadFormula(name.means))) this.#adding.add(name.name.toLowerCase())
    }
    for (const sheet of book.sheets)
      for (const table of sheet.parts.tables) this.#tables.set(table.name.toLowerCase(), { sheet, table })
  }
  readonly all = (formula: Formula, home: Home): readonly Reached[] => this.#walk(formula, home, true, 0)
  readonly added = (
    formula: Formula,
    home: Home,
  ): { readonly reached: readonly Reached[]; readonly restsOn: RestsOn } => {
    this.#restsOn = 'nothing'
    const { adds, every } = this.#wordsOf(formula),
      reached = adds ? this.#walk(formula, home, every, 0) : []
    return { reached, restsOn: this.#restsOn }
  }
  #rests(on: 'lines' | 'results'): void {
    if (this.#restsOn !== 'results') this.#restsOn = on
  }
  readonly mentioned = (formula: Formula): readonly Place[] =>
    freeWords(tokensRead(formula)).flatMap((token) => {
      const said = token.kind === 'table' ? token.table : token.kind === 'word' ? token.text : '',
        table = this.#tables.get(said.toLowerCase())
      return token.kind === 'word' && this.#names.has(said.toLowerCase())
        ? [placeOfDefined(said)]
        : table === undefined
          ? []
          : [placeOfTable(table.sheet.id, table.table.id)]
    })
  #adds({ parts }: Formula): boolean {
    return parts.some(
      (p) =>
        typeof p === 'string' &&
        (adders.test(p) ||
          (this.#adding.size > 0 &&
            (p.toLowerCase().match(/[\w.\\\u00c0-\uffff]+/g) ?? []).some((word) => this.#adding.has(word)))),
    )
  }
  #wordsOf(formula: Formula): Words {
    const text = formula.parts.map((p) => (typeof p === 'string' ? p : '\0')).join(''),
      known = this.#words.get(text)
    if (known !== undefined) return known
    const read = tokensRead(formula),
      places = formula.parts.flatMap((p, at) => (typeof p === 'string' ? [] : [at]))
    let seen = 0
    const made = {
      adds: this.#adds(formula),
      every: makesWords(read),
      tokens: freeWords(read).map((token) =>
        token.kind === 'reference' ? { kind: 'place' as const, at: places[seen++] ?? 0 } : token,
      ),
    }
    if (this.#words.size < mostTexts) this.#words.set(text, made)
    return made
  }
  #walk(formula: Formula, home: Home, every: boolean, deep: number): readonly Reached[] {
    if (deep > deepest) return []
    const { tokens } = this.#wordsOf(formula),
      found: Reached[] = [],
      inside: string[] = []
    for (const [i, token] of tokens.entries()) {
      const adding = every || inside.some((name) => adder.test(name) || this.#adding.has(name.toLowerCase()))
      if (token.kind === 'mark' && token.text === '(') {
        const before = tokens[i - 1]
        inside.push(before?.kind === 'word' && before.called ? before.text : '')
      } else if (token.kind === 'mark' && token.text === ')') inside.pop()
      else if (token.kind === 'place') {
        const part = formula.parts[token.at]
        if (adding && part !== undefined && typeof part !== 'string')
          addAll(found, this.#places(part, home, spills(tokens[i + 1])))
      } else if (token.kind === 'table') {
        if (adding) addAll(found, this.#inTable(token.table, readTableWords(token.text), home))
      } else if (token.kind === 'word')
        addAll(found, [
          ...this.#named(token, home, adding, deep),
          ...(adding && token.called && functionNamed(token.text)?.looks === 'elsewhere'
            ? this.#computed(token.text, formula, home)
            : []),
        ])
    }
    return found
  }
  #named(
    token: Extract<Token, { readonly kind: 'word' }>,
    home: Home,
    adding: boolean,
    deep: number,
  ): readonly Reached[] {
    const known = this.#names.get(token.text.toLowerCase()),
      name = known?.find((n) => n.sheet === home.sheet) ?? known?.find((n) => n.sheet === undefined)
    if (name !== undefined) {
      const means = loadFormula(name.means)
      return this.#walk(means, home, adding || this.#wordsOf(means).every, deep + 1)
    }
    return adding && !token.called && token.sheet === undefined ? this.#inTable(token.text, wholeTable, home) : []
  }
  #computed(by: string, { parts }: Formula, { sheet, row, column }: Home): readonly Reached[] {
    this.#rests('results')
    const known =
      row === undefined || column === undefined || calculatorOf(this.#book) === undefined
        ? []
        : precedents(this.#book, sheet, row, column)
    if (known.length > 0) return known.map((p) => ({ on: p.sheet, area: p.area, shape: 'range' }))
    return [
      ...new Set([
        sheet,
        ...(by.toUpperCase() === 'INDIRECT' ? this.#book.sheets.map((s) => s.id) : []),
        ...parts.flatMap((p) => (typeof p !== 'string' && p.sheet !== undefined ? [p.sheet] : [])),
      ]),
    ].flatMap((on) => {
      const there = this.#book.sheet(on),
        area =
          there === undefined
            ? undefined
            : areaIn(there, { fromRow: 1, toRow: mostRows, fromColumn: 1, toColumn: mostColumns })
      return area === undefined ? [] : [{ on, area, shape: 'range' as const }]
    })
  }
  #places(reference: Reference, home: Home, isSpilled: boolean): readonly Reached[] {
    const { area, shape, lastSheet } = reference,
      on = reference.sheet ?? home.sheet,
      first = this.#book.sheet(on)
    if (lastSheet !== undefined && first !== undefined) {
      this.#rests('lines')
      const order = this.#book.sheets.map((s) => s.id),
        [from = 0, to = 0] = [order.indexOf(on), order.indexOf(lastSheet)].sort((a, b) => a - b)
      return this.#book.sheets
        .slice(Math.max(0, from), to + 1)
        .map((sheet) => ({ on: sheet.id, shape, area: onOther(reference, first, sheet).area }))
    }
    if (isSpilled) this.#rests('results')
    const spilled = isSpilled ? first?.cell(area.fromRow, area.fromColumn)?.formula?.area : undefined
    return [spilled === undefined ? { on, area, shape } : { on, area: spilled, shape: 'range' }]
  }
  #inTable(name: string, words: TableWords, home: Home): readonly Reached[] {
    this.#rests('lines')
    const here = this.#tables.get(name.toLowerCase())
    if (here === undefined) return []
    const { sheet, table } = here,
      row = home.row === undefined || home.sheet !== sheet.id ? undefined : sheet.rows.positionOf(home.row)
    const box = tableBox(
        sheet,
        table,
        row === undefined && words.rows.includes('this row') ? { ...words, rows: ['data'] } : words,
        row,
      ),
      area = 'error' in box ? undefined : areaIn(sheet, box)
    return area === undefined ? [] : [{ on: sheet.id, area, shape: 'range' }]
  }
}
