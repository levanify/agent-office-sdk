import type { Element } from '@office/ooxml'
import { columnLetters } from '../model/address.ts'
import type { DrawnCell } from '../layout/draw-table.ts'
import { columnIds, rowIds, tableIn } from '../model/table-ids.ts'
import type { ShapeSpot } from './page-drawings.ts'
import type { Cells } from './states/choosing.ts'

export interface CellBox { readonly fromRow: number; readonly toRow: number; readonly fromColumn: number; readonly toColumn: number }
export function boxOfCells(shown: Element | undefined, cells: Cells | undefined): CellBox | undefined {
  const table = tableIn(shown)
  if (table === undefined || cells === undefined) return undefined
  const rows = rowIds(table), columns = columnIds(table), row = (id: string): number => rows.findIndex((r) => r === id), column = (id: string): number => columns.findIndex((c) => c === id), a = row(cells.from.row), b = row(cells.to.row), c = column(cells.from.column), d = column(cells.to.column)
  return a < 0 || b < 0 || c < 0 || d < 0 ? undefined : { fromRow: Math.min(a, b), toRow: Math.max(a, b), fromColumn: Math.min(c, d), toColumn: Math.max(c, d) }
}
export function tableSize(shown: Element | undefined): { readonly rows: number; readonly columns: number } { const table = tableIn(shown); return table === undefined ? { rows: 0, columns: 0 } : { rows: rowIds(table).length, columns: columnIds(table).length } }
export const addressOfCells = ({ fromRow, toRow, fromColumn, toColumn }: CellBox): string => { const first = `${columnLetters(fromColumn + 1)}${fromRow + 1}`, last = `${columnLetters(toColumn + 1)}${toRow + 1}`; return first === last ? first : `${first}:${last}` }
export const cellsIn = (spot: ShapeSpot, box: CellBox | undefined): readonly DrawnCell[] => (box === undefined ? [] : spot.drawn?.cells?.filter((c) => c.row <= box.toRow && c.row + c.rows > box.fromRow && c.column <= box.toColumn && c.column + c.columns > box.fromColumn) ?? [])
export const spotOfCell = ({ place }: Pick<DrawnCell, 'place'>): { readonly row: string; readonly column: string } => { const [, , row = '', column = ''] = place.split('/'); return { row, column } }
