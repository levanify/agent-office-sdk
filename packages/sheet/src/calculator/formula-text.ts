import { Schema } from 'effect'
import { refuse, type Refusal } from '@office/core'
import type { Area, Formula, FormulaPart, Reference, StoredFormula } from '../model/cell.ts'
import { LastingFormula } from '../model/cell.ts'
import { typedDigits } from '../model/digits.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { fileTokens } from './formula-file.ts'
import {
  areaOfBox,
  boxOfReference,
  moveReference,
  readReference,
  writeReference,
  writeSheetWords,
} from './formula-reference.ts'
import { Unreadable, bindSheet, tokensIn, withoutBound, type SheetWords, type Token } from './formula-tokens.ts'
import { tokensOf, treeFrom } from './formula-tree.ts'
import { readStored, writeStored } from './formula-stored.ts'
import { givesBlock } from './formula-shape.ts'
import { localWords } from './local-words.ts'
import { namedIn, sheetMeant } from './named-in.ts'
import { readTableWords, writeTableWords } from './table-words.ts'

export interface Where {
  readonly book: WorkbookReader
  readonly sheet: SheetReader
  readonly row?: number
  readonly column?: number
  readonly typed?: true
}
const longest = 8_192

export function readFormula(text: string, where: Where): Formula | Refusal<'invalid'> {
  return readingOf(text, where, (tokens) => ({
    kind: givesBlock(treeFrom(tokens), where.book, where.sheet, references(tokens)) ? 'dynamic' : 'plain',
    parts: partsOf(tokens),
    area: undefined,
  }))
}
function readingOf<T>(text: string, where: Where, take: (tokens: readonly Token[]) => T): T | Refusal<'invalid'> {
  const inside = text.startsWith('=') ? text.slice(1) : text
  if (inside.trim() === '') return refuse('invalid', 'The formula is empty')
  if (inside.length > longest) return refuse('invalid', `Excel allows ${longest} characters in a formula`)
  try {
    const typed = tokensIn(inside),
      local = localWords(typed)
    return take(
      typed.map((t, i) => (t.kind === 'table' && t.table === '' && local[i]?.isLocal === true ? t : settled(t, where))),
    )
  } catch (problem) {
    if (problem instanceof Unreadable) return refuse('invalid', problem.message)
    throw problem
  }
}
const patternOf = (parts: readonly FormulaPart[]): string =>
  parts.map((part) => (typeof part === 'string' ? part : `\u0002${part.shape}`)).join('\u0003')
export class RepeatedFormulas {
  readonly #readable = new Set<string>()
  parts(text: string, where: Where): readonly FormulaPart[] | Refusal<'invalid'> {
    return readingOf(text, where, (tokens) => {
      const parts = partsOf(tokens),
        pattern = patternOf(parts)
      if (!this.#readable.has(pattern)) {
        treeFrom(tokens)
        this.#readable.add(pattern)
      }
      return parts
    })
  }
}
const references = (tokens: readonly Token[]): readonly Reference[] =>
  tokens.flatMap((t) => (t.kind === 'reference' ? [t.reference] : []))
function sheetsNamed(
  words: SheetWords,
  book: WorkbookReader,
):
  | { readonly sheet: SheetReader['id']; readonly last: SheetReader['id'] | undefined; readonly on: SheetReader }
  | undefined {
  const first = words.book === undefined ? sheetMeant(book, words.first) : undefined,
    last = words.last === undefined ? undefined : sheetMeant(book, words.last)
  return first === undefined || (words.last !== undefined && last === undefined)
    ? undefined
    : { sheet: first.id, last: last?.id, on: first }
}
const withOwnSheet = <T extends Token & { readonly kind: 'word' }>(word: T, book: WorkbookReader): T => {
  const on =
    word.sheet === undefined || word.sheet.book !== undefined || word.sheet.last !== undefined
      ? undefined
      : sheetMeant(book, word.sheet.first)
  return on === undefined ? word : { ...word, sheet: { book: undefined, first: bindSheet(on.id), last: undefined } }
}
const shownWords = (text: string, book: WorkbookReader): string =>
  withoutBound(text, (id, name) => {
    const on = book.sheets.find((s) => s.id === id)
    return on === undefined
      ? '#REF!'
      : `${writeSheetWords({ book: undefined, first: on.name, last: undefined })}${name}`
  })
function settled(token: Token, where: Where): Token {
  if (token.kind === 'table')
    return { ...token, text: inTable(token), table: token.table === '' ? ownTable(where) : token.table }
  if (token.kind === 'word') return withOwnSheet(token, where.book)
  if (token.kind === 'number' && where.typed === true) return { ...token, text: typedDigits(token.text) }
  if (token.kind !== 'spot') return token
  const named = token.sheet === undefined ? undefined : sheetsNamed(token.sheet, where.book)
  if (token.sheet !== undefined && named === undefined) return { ...token, text: token.text.toUpperCase() }
  const reference = readReference(token.text, where.sheet, named)
  if (reference !== undefined) return { kind: 'reference', reference }
  if (/^[A-Za-z]{1,3}\d+$/.test(token.text))
    return withOwnSheet({ kind: 'word', text: token.text, sheet: token.sheet, called: false }, where.book)
  throw new Unreadable(`${token.text} is outside the sheet`)
}
const inTable = (token: { readonly text: string }): string =>
  writeTableWords(readTableWords(token.text), 'shown').slice(1, -1)
export function tableAt({ sheet, row, column }: Where): string | undefined {
  if (row === undefined || column === undefined) return undefined
  return sheet.parts.tables.find(({ area }) => {
    const box = boxOfReference(sheet, { shape: 'range', area })
    return (
      box !== undefined && row >= box.fromRow && row <= box.toRow && column >= box.fromColumn && column <= box.toColumn
    )
  })?.name
}
function ownTable(where: Where): string {
  const name = tableAt(where)
  if (name === undefined) throw new Unreadable('Name the table. Only a formula inside a table can leave its name out')
  return name
}
function textOf(token: Token): string {
  switch (token.kind) {
    case 'reference':
      return ''
    case 'spot':
    case 'word':
      return `${token.sheet === undefined ? '' : writeSheetWords(token.sheet)}${token.text}`
    case 'table':
      return `${token.table}[${token.text}]`
    case 'space':
    case 'number':
    case 'string':
    case 'error':
    case 'mark':
      return token.text
  }
}
export function partsOf(tokens: readonly Token[]): readonly FormulaPart[] {
  const parts: FormulaPart[] = []
  let text = ''
  for (const t of tokens) {
    if (t.kind !== 'reference') {
      text += textOf(t)
      continue
    }
    if (text !== '') parts.push(text)
    parts.push(t.reference)
    text = ''
  }
  if (text !== '') parts.push(text)
  return parts
}
const written = (tokens: readonly Token[], { book, sheet }: Where): string =>
  tokens
    .map((t) => (t.kind === 'reference' ? writeReference(book, sheet, t.reference) : shownWords(textOf(t), book)))
    .join('')

export function writeFormula(formula: Formula, where: Where): string {
  const own = tableAt(where)
  if (own === undefined)
    return formula.parts
      .map((p) => (typeof p === 'string' ? shownWords(p, where.book) : writeReference(where.book, where.sheet, p)))
      .join('')
  return written(
    tokensOf(formula).map((t) => (t.kind === 'table' && t.table === own ? { ...t, table: '' } : t)),
    where,
  )
}
const tokensInFile = (formula: Formula, where: Where): readonly Token[] =>
  fileTokens(tokensOf(formula), formula.kind, (name) => {
    const found = namedIn(where.book, { name, sheet: undefined }, where.sheet.id)
    return found !== undefined && found !== 'no such sheet'
  })
export const fileFormula = (formula: Formula, where: Where): string => written(tokensInFile(formula, where), where)
const mostPatterns = 20_000
export class FileFormulas {
  readonly #where: Where
  readonly #between = new Map<string, readonly string[]>()
  constructor(where: Where) {
    this.#where = where
  }
  written(formula: Formula): string {
    const pattern = `${formula.kind}\u0003${patternOf(formula.parts)}`,
      between = this.#between.get(pattern) ?? this.#learned(pattern, formula),
      { book, sheet } = this.#where
    let text = between[0] ?? '',
      at = 1
    for (const part of formula.parts)
      if (typeof part !== 'string') text += writeReference(book, sheet, part) + (between[at++] ?? '')
    return text
  }
  #learned(pattern: string, formula: Formula): readonly string[] {
    const between = ['']
    for (const token of tokensInFile(formula, this.#where))
      if (token.kind === 'reference') between.push('')
      else between.push(`${between.pop() ?? ''}${shownWords(textOf(token), this.#where.book)}`)
    if (this.#between.size >= mostPatterns) this.#between.clear()
    this.#between.set(pattern, between)
    return between
  }
}
export function storeFormula(formula: Formula): StoredFormula {
  const stored = { kind: formula.kind, text: Schema.decodeUnknownSync(LastingFormula)(writeStored(formula.parts)) }
  return formula.area === undefined ? stored : { ...stored, area: formula.area }
}
export const loadFormula = ({ kind, text, area }: StoredFormula): Formula => ({ kind, parts: readStored(text), area })

export function joinedText(parts: readonly FormulaPart[]): readonly FormulaPart[] {
  const out: FormulaPart[] = []
  for (const part of parts) {
    const before = out.at(-1)
    if (typeof part === 'string' && typeof before === 'string') out[out.length - 1] = before + part
    else out.push(part)
  }
  return out
}
export function moveFormula(
  formula: Formula,
  by: { readonly rows: number; readonly columns: number },
  where: { readonly book: WorkbookReader; readonly from: SheetReader; readonly to: SheetReader },
): Formula {
  const parts = joinedText(
    formula.parts.map((part): FormulaPart => {
      if (typeof part === 'string') return part
      const on = part.sheet === undefined ? undefined : where.book.sheet(part.sheet)
      return moveReference(part, by, on ?? where.from, on ?? where.to) ?? '#REF!'
    }),
  )
  return { ...formula, parts, area: formula.area === undefined ? undefined : movedArea(formula.area, by, where) }
}
function movedArea(
  area: Area,
  by: { readonly rows: number; readonly columns: number },
  { from, to }: { readonly from: SheetReader; readonly to: SheetReader },
): Area | undefined {
  const box = boxOfReference(from, { shape: 'range', area })
  return box === undefined
    ? undefined
    : areaOfBox(to, {
        fromRow: box.fromRow + by.rows,
        toRow: box.toRow + by.rows,
        fromColumn: box.fromColumn + by.columns,
        toColumn: box.toColumn + by.columns,
      })
}
export const referencesIn = (formula: Formula): readonly Reference[] =>
  formula.parts.filter((p) => typeof p !== 'string')
