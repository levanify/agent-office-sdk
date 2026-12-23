import type { Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { rowsOf } from './flow.ts'
import type { BlockId } from './ids.ts'
import { columnLetters, seatOfCell, seatsOf, type Seat } from './table-grid.ts'
import { idOf } from './tree.ts'

export function rowSpan(table: Element, seat: Seat): number {
  if (seat.merge !== 'start') return 1
  const rows = rowsOf(table)
  let span = 1
  for (let r = seat.row + 1; r < rows.length; r++) {
    const row = rows[r]
    if (
      row === undefined ||
      !seatsOf(row, r).some((s) => s.column === seat.column && s.wide === seat.wide && s.merge === 'goes-on')
    )
      break
    span++
  }
  return span
}
export interface DocumentCell {
  readonly table: BlockId
  readonly grid: Element
  readonly seat: Seat
  readonly anchor: string
  readonly rowSpan: number
  readonly columnSpan: number
}
export function describeCell(doc: DocReader, id: BlockId): DocumentCell | undefined {
  const cell = doc.find(id)
  if (cell?.name !== 'w:tc') return undefined
  const table = doc
    .storyOf(id)
    ?.pathTo(id)
    .findLast((e) => e.name === 'w:tbl')
  if (table === undefined) return undefined
  const own = idOf(table),
    seat = seatOfCell(table, cell)
  if (own === undefined || seat === undefined || seat.merge === 'goes-on') return undefined
  return {
    table: own,
    grid: table,
    seat,
    anchor: columnLetters(seat.column) + (seat.row + 1),
    rowSpan: rowSpan(table, seat),
    columnSpan: seat.wide,
  }
}
