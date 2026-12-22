import type { Refusal } from '@office/core'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { missing } from './refusing.ts'
import type { Spot } from './writing.ts'

export interface Here {
  readonly sheet: SheetReader
  readonly box: Box
}
export function hereOf(book: WorkbookReader, id: SheetId, area: Area): Here | undefined {
  const sheet = book.sheet(id),
    box = sheet === undefined ? undefined : boxIn(sheet, area)
  return sheet === undefined || box === undefined ? undefined : { sheet, box }
}
export const within = <R extends string>(
  here: Here | undefined,
  what: string,
  check: (here: Here) => Refusal<R> | undefined,
): Refusal<R | 'deleted'> | undefined => (here === undefined ? missing(what) : check(here))
export { filledIn } from '../model/filled-cells.ts'
export function spotsIn(sheet: SheetReader, box: Box): readonly Spot[] {
  const rows = Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i): RowKey | undefined =>
      sheet.rows.keyAt(box.fromRow + i),
    ),
    columns = Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i): ColumnKey | undefined =>
      sheet.columns.keyAt(box.fromColumn + i),
    )
  return rows.flatMap((row) =>
    row === undefined ? [] : columns.flatMap((column) => (column === undefined ? [] : [{ row, column }])),
  )
}
