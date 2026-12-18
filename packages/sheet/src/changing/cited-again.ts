import { isRefusal, type RawEdit } from '@office/core'
import { contains } from '../model/boxes.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { locate } from './where.ts'
import { whyLinked, type Spot } from './writing.ts'

export function citedAgain(book: WorkbookReader, sheet: SheetReader, spots: readonly Spot[], later: readonly RawEdit[]): boolean {
  const cites = later.flatMap(({ edit, at }) => { const found = edit === 'citeSource' && typeof at === 'string' ? locate(book, at) : undefined; return found === undefined || isRefusal(found) || found.sheet.id !== sheet.id ? [] : [found.box] })
  if (cites.length === 0) return false
  const left = spots.flatMap(({ row, column }) => { const r = sheet.rows.positionOf(row), c = sheet.columns.positionOf(column), box = r === undefined || c === undefined ? undefined : { fromRow: r, toRow: r, fromColumn: c, toColumn: c }; return box === undefined || cites.some((b) => contains(b, box)) ? [] : [box] })
  return whyLinked(book, sheet, left) === undefined
}
