import { placeFrom, type NonEmpty, type Place, type Touch } from '@office/core'
import { loadFormula, referencesIn } from '../calculator/formula-text.ts'
import type { Formula, Reference, StoredFormula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import { placeFromCorner } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { onOther } from './follow.ts'

interface Span { readonly ends: readonly [SheetId, SheetId]; readonly reference: Reference }
const gapAfter = (sheet: SheetId | null, gone?: SheetId): Place => placeFrom(`sheets/${sheet ?? 'first'}${gone === undefined ? '' : `/${gone}`}`)

function spansOf(book: WorkbookReader): readonly Span[] {
  const found: Span[] = []
  const add = (formula: Formula, home: SheetId | undefined): void => {
    for (const reference of referencesIn(formula)) { const first = reference.sheet ?? home; if (reference.lastSheet !== undefined && first !== undefined) found.push({ ends: [first, reference.lastSheet], reference }) }
  }
  const stored = (formula: StoredFormula | undefined, home: SheetId | undefined): void => { if (formula !== undefined) add(loadFormula(formula), home) }
  for (const { id, filledRows, parts } of book.sheets) {
    for (const line of filledRows.values()) for (const { formula } of line.values()) if (formula !== undefined) add(formula, id)
    for (const { columns } of parts.tables) for (const { formula, totalFormula } of columns) { stored(formula, id); stored(totalFormula, id) }
  }
  for (const { means, sheet } of book.names) stored(means, sheet)
  return found
}
const tab = (sheet: SheetId): Place => placeFrom(`tabs/${sheet}`)
const beside = (book: WorkbookReader, after: SheetId | null, own?: SheetId): readonly Touch[] => (after === null || book.sheets.findLast((s) => s.id !== own)?.id === after ? [] : [{ uses: tab(after), what: 'existence' }])
export const sheetComes = (book: WorkbookReader, after: SheetId | null): readonly Touch[] => [{ uses: gapAfter(after), what: 'content' }, ...beside(book, after)]
export function sheetMoves(book: WorkbookReader, sheet: SheetId, after: SheetId | null): NonEmpty<Touch> {
  const order = { writes: placeFrom('sheets'), what: 'format' } as const
  return spansOf(book).length === 0 ? [order, ...beside(book, after, sheet)] : [order, ...beside(book, after, sheet), { writes: gapAfter(sheet), what: 'content' }, { writes: gapAfter(after), what: 'content' }]
}
export function sheetGoes(book: WorkbookReader, id: SheetId): NonEmpty<Touch> {
  const spans = spansOf(book), gone = book.sheet(id), order = book.sheets.map((s) => s.id), at = order.indexOf(id), touches: Touch[] = []
  if (spans.length > 0) touches.push({ writes: gapAfter(id, id), what: 'content' })
  for (const { ends: [first, last], reference } of spans) {
    const other = first === id ? last : first, there = order.indexOf(other), stays = book.sheet(other)
    if (first !== id && last !== id || other === id) continue
    touches.push({ uses: placeFrom('sheets'), what: 'format' })
    const beside = order[there < at ? at - 1 : at + 1]
    if (beside !== undefined) touches.push({ uses: gapAfter(beside, beside), what: 'content' })
    if (there < at) touches.push({ writes: gapAfter(order[at - 1] ?? null, id), what: 'content' })
    if (Math.abs(there - at) !== 1 || gone === undefined || stays === undefined) continue
    const { area, shape } = first === id ? onOther(reference, gone, stays) : reference
    touches.push({ uses: placeFromCorner(other, area, shape === 'rows' || shape === 'columns' ? shape : 'cells'), what: 'existence' })
  }
  return [{ writes: placeFrom(id), what: 'existence' }, { writes: tab(id), what: 'existence' }, { uses: placeFrom(id), what: 'existence' }, ...new Map(touches.map((t) => [JSON.stringify(t), t])).values()]
}
