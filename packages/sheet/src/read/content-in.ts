import type { Place } from '@office/core'
import { storeFormula } from '../calculator/formula-text.ts'
import type { Cell } from '../model/cell.ts'
import { placeOfCell } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { spotIn } from './places.ts'

const saidBy = (cell: Cell): string => (cell.formula === undefined ? JSON.stringify(cell.typed) : `=${JSON.stringify(storeFormula(cell.formula)).replaceAll(/`[^`]*`|#REF!/g, '`')}`)
export function contentIn(book: WorkbookReader, place: Place): ReadonlyMap<Place, string> {
  const spot = spotIn(book, place), found = new Map<Place, string>()
  if (spot === undefined) return found
  const { sheet, box } = spot, lines = box.toRow - box.fromRow < sheet.filledRows.size ? Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i) => sheet.rows.keyAt(box.fromRow + i)).flatMap((row) => { const line = row === undefined ? undefined : sheet.filledRows.get(row); return row === undefined || line === undefined ? [] : [[row, line] as const] }) : sheet.filledRows
  for (const [row, line] of lines) {
    const at = sheet.rows.positionOf(row)
    if (at === undefined || at < box.fromRow || at > box.toRow) continue
    for (const [column, cell] of line) {
      const across = sheet.columns.positionOf(column)
      if (across !== undefined && across >= box.fromColumn && across <= box.toColumn && (cell.typed !== null || cell.formula !== undefined)) found.set(placeOfCell(sheet.id, row, column), saidBy(cell))
    }
  }
  return found
}
