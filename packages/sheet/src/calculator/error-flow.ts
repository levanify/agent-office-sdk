import { namedIn } from './named-in.ts'
import type { SheetId } from '../model/ids.ts'
import type { Formula } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { loadFormula } from './formula-text.ts'
import { tokensOf } from './formula-tree.ts'
import { functionNamed } from './function-list.ts'

const deepestNames = 20
export interface AboutCalls { readonly unsupported: readonly string[]; readonly unknownNames: readonly string[] }
function callsIn(formula: Formula, book: WorkbookReader, home: SheetId, take: (name: string, called: boolean) => void, deep = 0): void {
  const tokens = tokensOf(formula), bound = new Set<string>()
  for (const [i, token] of tokens.entries()) {
    if (token.kind === 'spot' && token.sheet?.book !== undefined) take(`[${token.sheet.book}]`, true)
    if (token.kind !== 'word' || !token.called && (token.text === 'TRUE' || token.text === 'FALSE')) continue
    const before = tokens.slice(0, i).findLast((t) => t.kind !== 'space'), after = tokens.slice(i + 1).find((t) => t.kind !== 'space'), lower = token.text.toLowerCase()
    if (!token.called && before?.kind === 'mark' && (before.text === '(' || before.text === ',') && after?.kind === 'mark' && after.text === ',' && tokens.some((t) => t.kind === 'word' && t.called && (t.text === 'LET' || t.text === 'LAMBDA'))) bound.add(lower)
    if (bound.has(lower)) continue
    if (token.called && functionNamed(token.text) !== undefined || token.text === 'LET' || token.text === 'LAMBDA') { take(token.text, true); continue }
    const found = namedIn(book, { name: token.text, sheet: token.sheet }, home), named = found === 'no such sheet' ? undefined : found
    const isTable = named === undefined && !token.called && token.sheet === undefined && book.sheets.some((s) => s.parts.tables.some((t) => t.name.toLowerCase() === lower))
    if (isTable) continue
    if (named === undefined || deep > deepestNames) take(token.text, token.called)
    else callsIn(loadFormula(named.means), book, named.sheet ?? home, take, deep + 1)
  }
}
export function passesErrorsOn(formula: Formula, book: WorkbookReader, home: SheetId): boolean {
  if (formula.kind === 'data_table') return false
  let passed = true
  callsIn(formula, book, home, (name, called) => { if (called && name !== 'LET' && name !== 'LAMBDA' && functionNamed(name)?.errors !== 'passed') passed = false })
  return passed
}
export function notCalculated(formula: Formula, book: WorkbookReader, home: SheetId): AboutCalls {
  const unsupported = new Set<string>(), unknownNames = new Set<string>()
  if (formula.kind === 'data_table') return { unsupported: [], unknownNames: [] }
  callsIn(formula, book, home, (name, called) => { if (!called) unknownNames.add(name); else if (functionNamed(name) === undefined && name !== 'LET' && name !== 'LAMBDA') unsupported.add(name) })
  return { unsupported: [...unsupported], unknownNames: [...unknownNames] }
}
