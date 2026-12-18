import { filtersOn, hides } from '../calculator/filtered-rows.ts'
import type { Box } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { keepDrawings } from './geometry.ts'
import { keptSize } from './kept-size.ts'
import type { Recording } from './recording.ts'

export function releaseRows(to: Recording, id: SheetId, was: Box, before: SheetReader = to.sheet(id)): void {
  const sheet = to.sheet(id), hidden = [...sheet.rowSizes].filter(([row, size]) => { const at = before.rows.positionOf(row); return size.filtered === true && at !== undefined && at >= was.fromRow && at <= was.toRow })
  if (hidden.length === 0) return
  const filters = filtersOn(sheet).map((filter) => hides(to.book, sheet, filter)), free = hidden.filter(([row]) => { const at = sheet.rows.positionOf(row); return at !== undefined && !filters.some((hidesRow) => hidesRow(at)) })
  keepDrawings(to, id, () => { to.rowSizes(id, new Map(free.map(([row, size]) => [row, keptSize({ ...size, hidden: false })]))) })
}
