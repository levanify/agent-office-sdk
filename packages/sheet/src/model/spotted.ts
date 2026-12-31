import type { LastingNumberOf } from '@office/core'
import type { Box, Spot } from './address.ts'
import type { AxisReader } from './axis.ts'
import { mostColumns, mostRows } from './ids.ts'
import { readAreaName, type Lines } from './place.ts'
import type { SheetReader, WorkbookReader } from './workbook.ts'

export interface Spotted {
  readonly sheet: SheetReader
  readonly box: Box
  readonly whole: Spot['whole']
}
export function filledBox(sheet: SheetReader): Box {
  const { rows, columns } = sheet.used
  return { fromRow: 1, fromColumn: 1, toRow: Math.max(1, rows), toColumn: Math.max(1, columns) }
}
export function spotIn(book: WorkbookReader, place: string): Spotted | undefined {
  const named = readAreaName(place),
    sheet = book.sheets.find((s) => s.id === named?.sheet)
  if (named === undefined || sheet === undefined) return undefined
  if (named.whole === 'sheet') return { sheet, box: filledBox(sheet), whole: 'sheet' }
  const rows = named.rows === undefined ? { from: 1, to: mostRows } : stillThere(sheet.rows, named.rows),
    columns = named.columns === undefined ? { from: 1, to: mostColumns } : stillThere(sheet.columns, named.columns)
  return rows === undefined || columns === undefined
    ? undefined
    : {
        sheet,
        whole: named.whole,
        box: { fromRow: rows.from, toRow: rows.to, fromColumn: columns.from, toColumn: columns.to },
      }
}
function stillThere<Name extends 'RowKey' | 'ColumnKey'>(
  axis: AxisReader<Name>,
  { from, to }: Lines<LastingNumberOf<Name>>,
): { readonly from: number; readonly to: number } | undefined {
  const turned = (axis.orderOf(from) ?? 0) > (axis.orderOf(to) ?? 0),
    first = axis.nearest(turned ? to : from, 'down'),
    last = axis.nearest(turned ? from : to, 'up'),
    top = first === undefined ? undefined : axis.positionOf(first),
    end = last === undefined ? undefined : axis.positionOf(last)
  return top === undefined || end === undefined || top > end ? undefined : { from: top, to: end }
}
