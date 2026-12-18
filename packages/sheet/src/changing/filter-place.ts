import { isRefusal, type Refusal } from '@office/core'
import type { Box } from '../model/address.ts'
import { areaIn, boxIn, crosses } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { TableId } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import { tableBox, tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Here } from './edit-parts.ts'
import { tableNamed } from './table-shape.ts'
import { locate } from './where.ts'
import { nameOf, whyProtected, type WhyNot } from './writing.ts'

export interface DataPlace { readonly sheet: SheetReader; readonly box: Box; readonly area: Area; readonly data: Box; readonly table: Table | undefined }
function dataPlace(sheet: SheetReader, box: Box, area: Area, table: Table | undefined): DataPlace {
  const known = table === undefined ? undefined : tableBox(sheet, table)
  if (known === undefined) return { sheet, box, area, data: { ...box, fromRow: Math.min(box.fromRow + 1, box.toRow) }, table: undefined }
  const whole = { ...known.box, toRow: known.lastData }
  return { sheet, box: whole, area: areaIn(sheet, whole) ?? area, data: { ...known.box, fromRow: known.firstData, toRow: known.lastData }, table }
}
export function filterPlace(book: WorkbookReader, range: string): DataPlace | Refusal<'invalid' | 'deleted' | 'not_allowed'> {
  const named = tableNamed(book, range)
  if (named !== undefined) return dataPlace(named.sheet, { fromRow: 1, toRow: 1, fromColumn: 1, toColumn: 1 }, named.table.area, named.table)
  const found = locate(book, range)
  if (isRefusal(found)) return found
  const { sheet, box } = found, table = tableBoxes(sheet).find((t) => crosses(t.box, box) && t.box.fromRow <= box.fromRow && t.box.toRow >= box.toRow)?.table, cut = found.whole === 'columns' ? { ...box, toRow: Math.max(2, sheet.used.rows) } : box
  return dataPlace(sheet, cut, areaIn(sheet, cut) ?? found.area, table)
}
export function whyNotFilter({ sheet, box }: Here, table: TableId | undefined, replace: boolean): WhyNot<'not_allowed' | 'elsewhere' | 'in_the_way'> | undefined {
  const stopped = whyProtected(sheet, 'autoFilter', 'filtering'), now = sheet.parts.filter === null ? undefined : boxIn(sheet, sheet.parts.filter.area)
  if (stopped !== undefined || table !== undefined) return stopped
  const other = tableBoxes(sheet).find((t) => crosses(t.box, box))
  if (other !== undefined) return { reason: 'in_the_way', message: `The table ${other.table.name} has its own filter. Name the table, or a range outside it` }
  return now === undefined || replace || now.fromRow === box.fromRow && now.fromColumn === box.fromColumn && now.toColumn === box.toColumn ? undefined : { reason: 'elsewhere', message: `The sheet has a filter in ${nameOf(sheet, now)}, and Excel allows one. Add "replace": true to move it here` }
}
export function spansOf(rows: readonly number[]): readonly (readonly [number, number])[] {
  const spans: (readonly [number, number])[] = []
  for (const row of rows) { const last = spans.at(-1); if (last !== undefined && last[1] + 1 === row) spans[spans.length - 1] = [last[0], row]; else spans.push([row, row]) }
  return spans
}
