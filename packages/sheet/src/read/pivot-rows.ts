import { isRefusal, refuse, type Refusal } from '@office/core'
import type { RowKey, SheetId } from '../model/ids.ts'
import { PivotLookup } from '../model/pivot-status.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellName, spotAt } from './places.ts'

interface PivotCursor { readonly revision: number; readonly at: string; readonly offset: number }
export interface PivotPage { readonly after?: PivotCursor; readonly limit?: number }
export interface PivotRow { readonly sheet: SheetId; readonly row: RowKey; readonly place: string; readonly position: number; readonly column: number }
export interface PivotRows { readonly rows: readonly PivotRow[]; readonly total: number; readonly next?: PivotCursor }

export function rowsBehind(book: WorkbookReader, revision: number, at: string, { after, limit = 100 }: PivotPage = {}): PivotRows | Refusal {
  if (after !== undefined && (after.revision !== revision || after.at !== at)) return refuse('changed_since', 'Read the pivot again before requesting more rows')
  const offset = after?.offset ?? 0
  if (!Number.isInteger(limit) || limit < 1 || limit > 1_000 || !Number.isInteger(offset) || offset < 0) return refuse('invalid', 'Use the returned cursor and request 1 to 1,000 rows')
  const spot = spotAt(book, at), box = spot?.box
  const members = box === undefined || spot?.whole !== 'cells' || box.fromColumn !== box.toColumn || box.fromRow !== box.toRow ? undefined : new PivotLookup(book).members(spot.sheet, box.fromRow, box.fromColumn)
  if (members === undefined) return refuse('invalid', 'Choose one pivot result cell')
  if (isRefusal(members)) return members
  const { source, rows, column } = members, end = offset + limit
  if (after !== undefined && offset >= rows.length) return refuse('invalid', 'Use the cursor from the previous page')
  const found: PivotRow[] = []
  for (const row of rows.slice(offset, end)) {
    const position = source.rows.positionOf(row)
    if (position === undefined) return refuse('deleted', 'A contributing row was removed')
    found.push({ place: cellName(source, position, column), sheet: source.id, row, position, column })
  }
  return { rows: found, total: rows.length, ...(end < rows.length ? { next: { revision, at, offset: end } } : {}) }
}
