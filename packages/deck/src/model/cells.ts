import { childrenOf, type Element } from '@office/ooxml'
import type { CellPlace } from './address.ts'
import { columnIds, rowIds } from './table-ids.ts'

export function cellPlace(table: Element, cell: CellPlace): { readonly row: Element; readonly element: Element; readonly at: { readonly row: number; readonly column: number } } | undefined {
  const at = { row: rowIds(table).indexOf(cell.row), column: columnIds(table).indexOf(cell.column) }
  const row = childrenOf(table, 'a:tr')[at.row], element = row === undefined ? undefined : childrenOf(row, 'a:tc')[at.column]
  return row === undefined || element === undefined || at.column < 0 ? undefined : { row, element, at }
}
