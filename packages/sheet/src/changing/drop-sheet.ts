import { followedChart } from '../calculator/chart-cells.ts'
import { loadFormula, storeFormula } from '../calculator/formula-text.ts'
import type { Formula, FormulaPart, StoredFormula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import { readAreaName } from '../model/place.ts'
import { joinedText } from './follow.ts'
import { each, formatRuleWith, inputRuleWith, tableWith } from './follow-parts.ts'
import type { Recording } from './recording.ts'

export function dropSheet(to: Recording, id: SheetId): void {
  const { book } = to, order = book.sheets.map((s) => s.id), at = order.indexOf(id)
  const without = (formula: Formula, home: SheetId): Formula => {
    const parts = formula.parts.map((part): FormulaPart => {
      if (typeof part === 'string') return part
      if (part.lastSheet === undefined) return (part.sheet ?? home) === id ? '#REF!' : part
      if (part.sheet !== id && part.lastSheet !== id) return part
      const up = order.indexOf(part.lastSheet) >= order.indexOf(part.sheet ?? home), next = order[part.sheet === id ? at + (up ? 1 : -1) : at - (up ? 1 : -1)]
      if (part.sheet === part.lastSheet || next === undefined) return '#REF!'
      return next === (part.sheet === id ? part.lastSheet : part.sheet) ? { ...part, sheet: next, lastSheet: undefined } : part.sheet === id ? { ...part, sheet: next } : { ...part, lastSheet: next }
    })
    return parts.some((p, i) => p !== formula.parts[i]) ? { ...formula, parts: joinedText(parts) } : formula
  }
  for (const sheet of book.sheets) {
    if (sheet.id === id) continue
    const kept = (stored: StoredFormula | undefined): StoredFormula | undefined => { if (stored?.text.includes('`') !== true) return stored; const formula = loadFormula(stored), next = without(formula, sheet.id); return next === formula ? stored : storeFormula(next) }
    for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) { const next = cell.formula === undefined ? undefined : without(cell.formula, sheet.id); if (next !== cell.formula) to.content(sheet.id, row, column, { ...cell, formula: next }) }
    to.part(sheet.id, 'inputRules', each(sheet.parts.inputRules, (rule) => inputRuleWith(rule, kept)))
    to.part(sheet.id, 'formatRules', each(sheet.parts.formatRules, (rule) => formatRuleWith(rule, kept)))
    to.part(sheet.id, 'tables', each(sheet.parts.tables, (table) => tableWith(table, kept)))
    to.part(sheet.id, 'sparklines', each(sheet.parts.sparklines, (line) => { const source = kept(line.source) ?? line.source; return source === line.source ? line : { ...line, source } }))
    to.part(sheet.id, 'drawings', each(sheet.parts.drawings, (drawing) => followedChart(drawing, kept)))
  }
  to.names(each(book.names, (name) => { if (name.sheet === id) return undefined; const formula = loadFormula(name.means), next = without(formula, name.sheet ?? id); return next === formula ? name : { ...name, means: storeFormula(next) } }))
  const here = (at: string): boolean => readAreaName(at)?.sheet === id, { comments, links, sources } = book.margin
  to.comments(comments.filter((c) => here(c.at)).map((c) => [c.id, undefined]))
  to.citedLinks(links.filter((l) => here(l.at)).map((l) => [l.id, undefined]))
  to.sources(sources.filter((s) => here(s.at)).map((s) => [s.id, undefined]))
  to.removeSheet(id)
}
