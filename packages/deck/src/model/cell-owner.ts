import type { Element } from '@office/ooxml'
import type { CellPlace } from './address.ts'
import { cellPlace } from './cells.ts'
import { columnIds, rowIds } from './table-ids.ts'
import { ownersOf } from './table-shape.ts'

export function cellAt(table: Element, row: number, column: number): CellPlace | undefined {
  const r = rowIds(table)[row],
    c = columnIds(table)[column]
  return r === undefined || c === undefined ? undefined : { row: r, column: c }
}
export function ownerOf(table: Element, cell: CellPlace): CellPlace | undefined {
  const at = cellPlace(table, cell)?.at,
    owner = at === undefined ? undefined : ownersOf(table)[at.row]?.[at.column]
  return owner === undefined ? undefined : cellAt(table, owner.row, owner.column)
}
