import type { Box } from '../model/address.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import type { Formula, Reference } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxIn, contains, crosses } from '../model/boxes.ts'

export interface CellAt { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }
const adders = /\b(SUM|SUMIFS?|SUMPRODUCT|SUBTOTAL|AGGREGATE)\(/i

export function referencesOf(book: WorkbookReader, formula: Formula, home: SheetId): readonly (Reference & { readonly on: SheetId })[] {
  const found: (Reference & { readonly on: SheetId })[] = []
  for (const part of formula.parts) {
    if (typeof part !== 'string') found.push({ ...part, on: part.sheet ?? home })
    else if (book.names.length > 0) for (const name of wordsIn(part)) found.push(...namedArea(book, name, home))
  }
  return found
}
function namedArea(book: WorkbookReader, name: string, home: SheetId): readonly (Reference & { readonly on: SheetId })[] {
  const wanted = name.toLowerCase(), known = book.names.find((n) => n.name.toLowerCase() === wanted && (n.sheet === undefined || n.sheet === home))
  if (known === undefined) return []
  const formula = loadFormula(known.means)
  return formula.parts.flatMap((p) => (typeof p === 'string' ? [] : [{ ...p, on: p.sheet ?? home }]))
}
const wordsIn = (text: string): readonly string[] => text.replace(/"(?:[^"]|"")*"/g, '').match(/[A-Za-z_\\\u00c0-\uffff][\w.\\\u00c0-\uffff]*(?![\w.(\u00c0-\uffff[])/g) ?? []

export function addedUp(book: WorkbookReader, formula: Formula, home: SheetId): readonly (Reference & { readonly on: SheetId })[] {
  if (!formula.parts.some((p) => typeof p === 'string' && adders.test(p))) return []
  const inside: string[] = [], found: (Reference & { readonly on: SheetId })[] = []
  const adding = (): boolean => /^(SUM|SUMIFS?|SUMPRODUCT|SUBTOTAL|AGGREGATE)$/i.test(inside.at(-1) ?? '')
  for (const part of formula.parts) {
    if (typeof part !== 'string') { if (adding()) found.push({ ...part, on: part.sheet ?? home }); continue }
    for (const [token] of part.matchAll(/"(?:[^"]|"")*"|[\w.\\\u00c0-\uffff]+\(|\(|\)|[A-Za-z_\\\u00c0-\uffff][\w.\\\u00c0-\uffff]*/g)) {
      if (token.endsWith('(')) inside.push(token.slice(0, -1))
      else if (token === ')') inside.pop()
      else if (adding() && !token.startsWith('"')) found.push(...namedArea(book, token, home))
    }
  }
  return found
}
export function totalsOver(book: WorkbookReader, on: SheetReader, boxes: readonly Box[], way: 'touch' | 'across' = 'touch'): readonly CellAt[] {
  if (boxes.length === 0) return []
  const totals: CellAt[] = [], around = boxes.reduce((a, b) => ({ fromRow: Math.min(a.fromRow, b.fromRow), fromColumn: Math.min(a.fromColumn, b.fromColumn), toRow: Math.max(a.toRow, b.toRow), toColumn: Math.max(a.toColumn, b.toColumn) }))
  for (const sheet of book.sheets) for (const [row, line] of sheet.filledRows) for (const [column, { formula }] of line) {
    if (formula === undefined) continue
    const hit = addedUp(book, formula, sheet.id).some((r) => { const box = r.on === on.id ? boxIn(on, r.area) : undefined; return box !== undefined && crosses(box, around) && boxes.some((b) => (way === 'touch' ? crosses(b, box) : contains(box, b))) })
    if (hit) totals.push({ sheet: sheet.id, row, column })
  }
  return totals
}
