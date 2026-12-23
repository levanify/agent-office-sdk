import { placeFrom } from '@office/core'
import { filtersOn } from '../calculator/filtered-rows.ts'
import type { Box } from '../model/address.ts'
import type { Run } from '../model/axis.ts'
import { crosses } from '../model/boxes.ts'
import { rowKey, type RowKey, type SheetId } from '../model/ids.ts'
import { placeOfRows } from '../model/place.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import { keepDrawings } from './geometry.ts'
import { filterSize } from './kept-size.ts'
import { rowRuns, rowsIn } from './new-keys.ts'
import type { Recording } from './recording.ts'
import { hiddenByFilters } from './released-rows.ts'
import type { Touches } from './touching.ts'

type Rows = readonly Run<'RowKey'>[]
export function colourRows(sheet: SheetReader, boxes: readonly Box[]): Rows {
  const ranges = filtersOn(sheet)
    .filter(({ data, columns }) =>
      columns.some((c) => {
        if (c.fill === undefined && c.font === undefined) return false
        const at = sheet.columns.positionOf(c.column)
        return at !== undefined && boxes.some((box) => crosses(box, { ...data, fromColumn: at, toColumn: at }))
      }),
    )
    .map(({ data }) => [data.fromRow, data.toRow] as const)
  return rowRuns(sheet.rows, ranges)
}
export function maskTouches(touches: Touches, sheet: SheetReader, rows: Rows): void {
  for (const run of rows) touches.writes(placeOfRows(sheet.id, run.first, rowKey(run.first + run.count - 1)), 'format')
  for (const { table, data } of filtersOn(sheet)) {
    if (
      !rows.some((run) => {
        const first = sheet.rows.positionOf(run.first),
          last = sheet.rows.positionOf(rowKey(run.first + run.count - 1))
        return first !== undefined && last !== undefined && first <= data.toRow && last >= data.fromRow
      })
    )
      continue
    touches.uses(placeFrom(`${sheet.id}/filter/${table ?? 'sheet'}`), 'content')
    touches.boxes(sheet, [data], 'uses', 'content')
    touches.boxes(sheet, [data], 'uses', 'format')
  }
}
export function refreshColours(to: Recording, id: SheetId, rows: Rows): void {
  const sheet = to.sheet(id),
    hidden = hiddenByFilters(to.book, sheet),
    changes = new Map<RowKey, LineSize | undefined>()
  for (const key of rowsIn(rows)) {
    const at = sheet.rows.positionOf(key)
    if (at === undefined) continue
    const filter = hidden(at),
      size = sheet.rowSizes.get(key)
    if (filter !== (size?.filtered === true)) changes.set(key, filterSize(size, filter))
  }
  if (changes.size > 0)
    keepDrawings(to, id, () => {
      to.rowSizes(id, changes)
    })
}
