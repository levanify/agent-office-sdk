import { tableBox } from '../calculator/table-box.ts'
import { areaIn } from '../model/boxes.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import { storeFormula, loadFormula } from '../calculator/formula-text.ts'
import { writeSheetWords } from '../calculator/formula-reference.ts'
import { readTableWords, writeTableWords } from '../calculator/table-words.ts'
import { tokensOf } from '../calculator/formula-tree.ts'
import type { Token } from '../calculator/formula-tokens.ts'
import type { Formula, FormulaPart, StoredFormula } from '../model/cell.ts'
import { joinedText } from './follow.ts'
import { each, formatRuleWith, inputRuleWith, tableWith } from './follow-parts.ts'
import type { Recording } from './recording.ts'

const written = (token: Token): FormulaPart => {
  switch (token.kind) {
    case 'reference': return token.reference
    case 'spot': case 'word': return `${token.sheet === undefined ? '' : writeSheetWords(token.sheet)}${token.text}`
    case 'table': return `${token.table}[${token.text}]`
    case 'space': case 'number': case 'string': case 'error': case 'mark': return token.text
  }
}
export function withTokens(formula: Formula, change: (token: Token) => Token): Formula {
  const tokens = tokensOf(formula), next = tokens.map(change)
  return next.every((t, i) => t === tokens[i]) ? formula : { ...formula, parts: joinedText(next.map(written)) }
}
export interface Home { readonly sheet: SheetId | undefined; readonly row?: RowKey; readonly column?: ColumnKey }
export function everyFormula(to: Recording, concerns: (text: string) => boolean, change: (formula: Formula, home: Home) => Formula): void {
  const { book } = to, texts = (formula: Formula): boolean => formula.parts.some((p) => typeof p === 'string' && concerns(p))
  const keptOn = (home: Home) => (stored: StoredFormula | undefined): StoredFormula | undefined => {
    if (stored === undefined || !concerns(stored.text)) return stored
    const formula = loadFormula(stored), next = change(formula, home)
    return next === formula ? stored : storeFormula(next)
  }
  for (const sheet of book.sheets) {
    const kept = keptOn({ sheet: sheet.id })
    for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) {
      const { formula } = cell, next = formula === undefined || !texts(formula) ? formula : change(formula, { sheet: sheet.id, row, column })
      if (next !== formula) to.content(sheet.id, row, column, { ...cell, formula: next })
    }
    to.part(sheet.id, 'inputRules', each(sheet.parts.inputRules, (rule) => inputRuleWith(rule, kept)))
    to.part(sheet.id, 'formatRules', each(sheet.parts.formatRules, (rule) => formatRuleWith(rule, kept)))
    to.part(sheet.id, 'tables', each(sheet.parts.tables, (table) => tableWith(table, kept)))
    to.part(sheet.id, 'sparklines', each(sheet.parts.sparklines, (line) => { const source = kept(line.source) ?? line.source; return source === line.source ? line : { ...line, source } }))
  }
  to.names(each(book.names, (name) => { const means = keptOn({ sheet: name.sheet })(name.means) ?? name.means; return means === name.means ? name : { ...name, means } }))
}
const named = (name: string, names: ReadonlyMap<string, string>): string => names.get(name.toLowerCase()) ?? name
export function renameHeadings(to: Recording, table: string, names: ReadonlyMap<string, string>): void {
  const wanted = table.toLowerCase(), lower = new Map([...names].map(([from, next]) => [from.toLowerCase(), next]))
  everyFormula(to, (text) => text.toLowerCase().includes(`${wanted}[`), (formula) => withTokens(formula, (t) => {
    if (t.kind !== 'table' || t.table.toLowerCase() !== wanted) return t
    const words = readTableWords(t.text), from = words.from === undefined ? undefined : named(words.from, lower), last = words.to === undefined ? undefined : named(words.to, lower)
    return from === words.from && last === words.to ? t : { ...t, text: writeTableWords({ ...words, from, to: last }, 'shown').slice(1, -1) }
  }))
}
export function renameTable(to: Recording, from: string, next: string): void {
  const wanted = from.toLowerCase()
  everyFormula(to, (text) => text.toLowerCase().includes(wanted), (formula) => withTokens(formula, (t) => {
    if (t.kind === 'table' && t.table.toLowerCase() === wanted) return { ...t, table: next }
    return t.kind === 'word' && !t.called && t.sheet === undefined && t.text.toLowerCase() === wanted ? { ...t, text: next } : t
  }))
}
export function tableGone(to: Recording, on: SheetId, table: Table): void {
  const wanted = table.name.toLowerCase(), sheet = to.sheet(on)
  const plain = (text: string, home: Home): FormulaPart => {
    const words = readTableWords(text), row = home.row === undefined || home.sheet !== on ? undefined : sheet.rows.positionOf(home.row), box = tableBox(sheet, table, words, row)
    if ('error' in box) return box.error === '#VALUE!' ? '#VALUE!' : '#REF!'
    const area = areaIn(sheet, box), loose = words.rows.includes('this row'), one = box.fromRow === box.toRow && box.fromColumn === box.toColumn
    return area === undefined ? '#REF!' : { shape: one ? 'cell' : 'range', sheet: home.sheet === on ? undefined : on, lastSheet: undefined, area, fixed: { fromRow: !loose, toRow: !loose, fromColumn: true, toColumn: true } }
  }
  everyFormula(to, (text) => text.toLowerCase().includes(wanted), (formula, home) => {
    const tokens = tokensOf(formula), ours = (t: Token): boolean => t.kind === 'table' && t.table.toLowerCase() === wanted || t.kind === 'word' && !t.called && t.sheet === undefined && t.text.toLowerCase() === wanted
    return tokens.some(ours) ? { ...formula, parts: joinedText(tokens.map((t) => (ours(t) ? plain(t.kind === 'table' ? t.text : '', home) : written(t)))) } : formula
  })
}
