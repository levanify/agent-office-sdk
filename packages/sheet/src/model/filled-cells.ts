import type { Box } from './address.ts'
import type { RowKey, ColumnKey } from './ids.ts'
import type { SheetReader } from './workbook.ts'
export interface Occupied {
  readonly row: RowKey
  readonly column: ColumnKey
  readonly at: { readonly row: number; readonly column: number }
}
export function* filledIn(sheet: SheetReader, box: Box): Generator<Occupied> {
  const last = box.toRow - box.fromRow,
    every = last > sheet.filledRows.size
  const line = function* (row: RowKey, at: number): Generator<Occupied> {
    for (const column of sheet.cellsIn(row)?.keys() ?? []) {
      const c = sheet.columns.positionOf(column)
      if (c !== undefined && c >= box.fromColumn && c <= box.toColumn) yield { row, column, at: { row: at, column: c } }
    }
  }
  if (every)
    for (const row of sheet.filledRows.keys()) {
      const at = sheet.rows.positionOf(row)
      if (at !== undefined && at >= box.fromRow && at <= box.toRow) yield* line(row, at)
    }
  if (!every)
    for (let at = box.fromRow; at <= box.toRow; at++) {
      const row = sheet.rows.keyAt(at)
      if (row !== undefined) yield* line(row, at)
    }
}
