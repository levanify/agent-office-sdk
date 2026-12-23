import type { DeckReader } from '../model/deck.ts'
import { tableAppearance } from './table-appearance.ts'
import { numberAt, type Element } from '@office/ooxml'
import { columnLetters, type CellPlace } from '../model/address.ts'
import { cellPlace } from '../model/cells.ts'
import { toPoints } from '../model/ids.ts'
import { acrossOf, cellsOf, downOf, gridOf, isCovered, rowsOf } from '../model/table-cells.ts'
import { columnIds, rowIds, tableIn } from '../model/table-ids.ts'
import { ownersOf } from '../model/table-shape.ts'

const address = (row: number, column: number) => columnLetters(column + 1) + (row + 1)
export function tableGrid(shape: Element) {
  const table = tableIn(shape)
  if (!table) return undefined
  const rows = rowsOf(table),
    columns = gridOf(table)
  const spans: string[] = []
  rows.forEach((r, y) =>
    cellsOf(r).forEach((cell, x) => {
      if (isCovered(cell)) return
      const down = downOf(cell),
        across = acrossOf(cell)
      if (
        (down > 1 || across > 1) &&
        Number.isInteger(down) &&
        Number.isInteger(across) &&
        down > 0 &&
        across > 0 &&
        y + down <= rows.length &&
        x + across <= columns.length
      )
        spans.push(address(y, x) + ':' + address(y + down - 1, x + across - 1))
    }),
  )
  return {
    rows: rowIds(table).map((id, y) => ({ id, height: Math.max(0, toPoints(numberAt(rows[y], 'h') ?? 0)) })),
    columns: columnIds(table).map((id, x) => ({ id, width: Math.max(0, toPoints(numberAt(columns[x], 'w') ?? 0)) })),
    spans,
  }
}
export function tableCell(deck: DeckReader, slide: string, shape: Element, cell: CellPlace) {
  const table = tableIn(shape)
  if (!table) return undefined
  const here = cellPlace(table, cell)?.at
  if (!here) return undefined
  const owners = ownersOf(table),
    owner = owners[here.row]?.[here.column]
  if (!owner || !Number.isInteger(owner.down) || !Number.isInteger(owner.across) || owner.down < 1 || owner.across < 1)
    return undefined
  const appearance = tableAppearance(deck, slide, table, owners, owner)
  return {
    ...(appearance ? { appearance } : {}),
    owner: address(owner.row, owner.column),
    covered: owner.row !== here.row || owner.column !== here.column,
    rowSpan: owner.down,
    columnSpan: owner.across,
  }
}
