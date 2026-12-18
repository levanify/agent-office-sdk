import type { Refusal } from '@office/core'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { missing } from './refusing.ts'
import type { Spot } from './writing.ts'

export interface Here { readonly sheet: SheetReader; readonly box: Box }
export function hereOf(book: WorkbookReader, id: SheetId, area: Area): Here | undefined {
  const sheet = book.sheet(id), box = sheet === undefined ? undefined : boxIn(sheet, area)
  return sheet === undefined || box === undefined ? undefined : { sheet, box }
}
export const within = <R extends string>(here: Here | undefined, what: string, check: (here: Here) => Refusal<R> | undefined): Refusal<R | 'deleted'> | undefined => (here === undefined ? missing(what) : check(here))
export function* filledIn(sheet: SheetReader, box: Box): Generator<Spot & { readonly at: { readonly row: number; readonly column: number } }> {
  const last = box.toRow - box.fromRow, every = last > sheet.filledRows.size
  const line = function* (row: RowKey, at: number): Generator<Spot & { readonly at: { readonly row: number; readonly column: number } }> {
    for (const column of sheet.cellsIn(row)?.keys() ?? []) { const c = sheet.columns.positionOf(column); if (c !== undefined && c >= box.fromColumn && c <= box.toColumn) yield { row, column, at: { row: at, column: c } } }
  }
  if (every) for (const row of sheet.filledRows.keys()) { const at = sheet.rows.positionOf(row); if (at !== undefined && at >= box.fromRow && at <= box.toRow) yield* line(row, at) }
  if (!every) for (let at = box.fromRow; at <= box.toRow; at++) { const row = sheet.rows.keyAt(at); if (row !== undefined) yield* line(row, at) }
}
export function spotsIn(sheet: SheetReader, box: Box): readonly Spot[] {
  const rows = Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i): RowKey | undefined => sheet.rows.keyAt(box.fromRow + i)), columns = Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i): ColumnKey | undefined => sheet.columns.keyAt(box.fromColumn + i))
  return rows.flatMap((row) => (row === undefined ? [] : columns.flatMap((column) => (column === undefined ? [] : [{ row, column }]))))
}
