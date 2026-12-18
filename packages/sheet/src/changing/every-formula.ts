import { followedChart } from '../calculator/chart-cells.ts'
import { loadFormula, storeFormula } from '../calculator/formula-text.ts'
import type { Formula, FormulaPart, Reference, StoredFormula } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import { each, formatRuleWith, inputRuleWith, tableWith } from './follow-parts.ts'
import type { Recording } from './recording.ts'

export interface Home { readonly sheet: SheetId | undefined; readonly row?: RowKey; readonly column?: ColumnKey }
export interface Wanted { readonly part: (part: FormulaPart) => boolean; readonly stored: (text: string) => boolean }
export const withWords = (says: (text: string) => boolean): Wanted => ({ part: (part) => typeof part === 'string' && says(part), stored: says })
export const withReferences = (fits: (reference: Reference) => boolean): Wanted => ({ part: (part) => typeof part !== 'string' && fits(part), stored: (text) => text.includes('`') })

export function everyFormula(to: Recording, wanted: Wanted, change: (formula: Formula, home: Home) => Formula, except?: SheetId): void {
  const { book } = to
  const keptOn = (home: Home) => (stored: StoredFormula | undefined): StoredFormula | undefined => {
    if (stored === undefined || !wanted.stored(stored.text)) return stored
    const formula = loadFormula(stored), next = change(formula, home)
    return next === formula ? stored : storeFormula(next)
  }
  for (const sheet of book.sheets) {
    if (sheet.id === except) continue
    const kept = keptOn({ sheet: sheet.id })
    for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) {
      const { formula } = cell, next = formula?.parts.some(wanted.part) === true ? change(formula, { sheet: sheet.id, row, column }) : formula
      if (next !== formula) to.content(sheet.id, row, column, { ...cell, formula: next })
    }
    to.part(sheet.id, 'inputRules', each(sheet.parts.inputRules, (rule) => inputRuleWith(rule, kept)))
    to.part(sheet.id, 'formatRules', each(sheet.parts.formatRules, (rule) => formatRuleWith(rule, kept)))
    to.part(sheet.id, 'tables', each(sheet.parts.tables, (table) => tableWith(table, kept)))
    to.part(sheet.id, 'sparklines', each(sheet.parts.sparklines, (line) => { const source = kept(line.source) ?? line.source; return source === line.source ? line : { ...line, source } }))
    to.part(sheet.id, 'drawings', each(sheet.parts.drawings, (drawing) => followedChart(drawing, kept)))
  }
  to.names(each(book.names, (name) => { const means = keptOn({ sheet: name.sheet })(name.means) ?? name.means; return means === name.means ? name : { ...name, means } }))
}
