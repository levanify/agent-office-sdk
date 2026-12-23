import { visibility } from '../model/line-visibility.ts'
import { filtersOn, hides } from '../calculator/filtered-rows.ts'
import type { Touch } from '@office/core'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn } from '../model/boxes.ts'
import type { SheetId, TableId } from '../model/ids.ts'
import { placeOfArea, placeOfRows } from '../model/place.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { keepDrawings } from './geometry.ts'
import { keptSize } from './kept-size.ts'
import type { Recording } from './recording.ts'

export function hiddenByFilters(
  book: WorkbookReader,
  sheet: SheetReader,
  except?: { readonly table: TableId | undefined },
): (row: number) => boolean {
  const filters = filtersOn(sheet)
    .filter((f) => except === undefined || f.table !== except.table)
    .map((filter) => hides(book, sheet, filter))
  return (row) => filters.some((hidesRow) => hidesRow(row))
}
export function judgedAgain(sheet: SheetReader, was: Box, except: TableId | undefined): readonly Touch[] {
  const others = filtersOn(sheet).filter(
    (f) => f.table !== except && f.data.fromRow <= was.toRow && f.data.toRow >= was.fromRow,
  )
  return others.flatMap(({ data, columns }) =>
    columns.flatMap(({ column }) => {
      const at = sheet.columns.positionOf(column),
        area = at === undefined ? undefined : areaIn(sheet, { ...data, fromColumn: at, toColumn: at })
      return area === undefined ? [] : [{ uses: placeOfArea(sheet.id, area), what: 'content' } as const]
    }),
  )
}
export function rowsFreed(sheet: SheetReader, { id, filter }: Pick<Table, 'id' | 'filter'>): readonly Touch[] {
  const was = filter === undefined ? undefined : boxIn(sheet, filter.area)
  if (was === undefined) return []
  const freed = [...sheet.rowSizes].flatMap(([row, size]) => {
    const at = sheet.rows.positionOf(row)
    return size.filtered === true && at !== undefined && at >= was.fromRow && at <= was.toRow
      ? [{ writes: placeOfRows(sheet.id, row), what: 'format' } as const]
      : []
  })
  return freed.length === 0 ? [] : [...freed, ...judgedAgain(sheet, was, id)]
}
export function releaseRows(to: Recording, id: SheetId, was: Box, before: SheetReader = to.sheet(id)): void {
  const sheet = to.sheet(id),
    hidden = [...sheet.rowSizes].filter(([row, size]) => {
      const at = before.rows.positionOf(row)
      return size.filtered === true && at !== undefined && at >= was.fromRow && at <= was.toRow
    })
  if (hidden.length === 0) return
  const stays = hiddenByFilters(to.book, sheet),
    free = hidden.filter(([row]) => {
      const at = sheet.rows.positionOf(row)
      return at !== undefined && !stays(at)
    })
  keepDrawings(to, id, () => {
    to.rowSizes(id, new Map(free.map(([row, size]) => [row, keptSize(visibility(size, { filtered: false }))])))
  })
}
