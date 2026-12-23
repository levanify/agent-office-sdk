import { refuse } from '@office/core'
import { child, childrenOf, withChildren, type Element } from '@office/ooxml'
import { gridOf, rowsOf } from './flow.ts'
import { mapCells, mapRows } from './table-changes.ts'
import { columnCount, seatsOf } from './table-grid.ts'
import type { Invalid } from './targets.ts'
import { drop, idOf, put, withProperties } from './tree.ts'

interface Move {
  readonly axis: 'row' | 'column'
  readonly from: number
  readonly count?: number | undefined
  readonly to: number
}
function ordered<T>(entries: readonly T[], move: Move): T[] {
  const result = [...entries]
  const range = result.splice(move.from - 1, move.count ?? 1)
  result.splice(move.to - 1, 0, ...range)
  return result
}
function retainHeader(row: Element, position: Element): Element {
  const flag = child(child(position, 'w:trPr'), 'w:tblHeader')
  if (flag === child(child(row, 'w:trPr'), 'w:tblHeader')) return row
  return withProperties(row, 'w:trPr', (p) => (flag === undefined ? drop(p, 'w:tblHeader') : put(p, flag)))
}
export function moveGrid(
  table: Element,
  request: Omit<Move, 'from'> & { readonly from: number | string },
): Element | Invalid {
  if (typeof request.from === 'number') return movedGrid(table, { ...request, from: request.from })
  for (const [i, row] of rowsOf(table).entries()) {
    const seat = seatsOf(row, i).find((s) => idOf(s.cell) === request.from)
    if (seat !== undefined)
      return movedGrid(table, { ...request, from: (request.axis === 'row' ? i : seat.column) + 1 })
  }
  return refuse('invalid', 'Choose a cell in the table being moved')
}
function movedGrid(table: Element, move: Move): Element | Invalid {
  const rows = rowsOf(table),
    count = move.count ?? 1,
    size = move.axis === 'row' ? rows.length : columnCount(table)
  if (count > size || move.from > size - count + 1 || move.to > size - count + 1)
    return refuse('invalid', 'The selected range or destination extends beyond the table')
  if (move.from === move.to) return table
  const position = (i: number): number => {
    const from = move.from - 1,
      to = move.to - 1
    if (i >= from && i < from + count) return to + i - from
    if (i < from && i >= to) return i + count
    if (i >= from + count && i < to + count) return i - count
    return i
  }
  if (move.axis === 'row') {
    if (childrenOf(table, 'w:tr').length !== rows.length)
      return refuse('invalid', 'Moving rows across content controls would alter their scope')
    for (const [i, row] of rows.entries()) {
      if (position(i) !== position(i - 1) + 1 && seatsOf(row, i).some((s) => s.merge === 'goes-on'))
        return refuse('invalid', 'Move the entire merged cell without splitting its rows')
    }
    const moved = ordered(rows, move)
    return mapRows(table, (row, i) => [retainHeader(moved[i] ?? row, row)])
  }
  const grid = child(table, 'w:tblGrid'),
    columns = gridOf(table)
  if (grid === undefined || columns.length !== size)
    return refuse('invalid', 'A complete column grid is required to move columns')
  const nextRows: Element[] = []
  for (const [i, row] of rows.entries()) {
    const seats = seatsOf(row, i)
    if (childrenOf(row, 'w:tc').length !== seats.length)
      return refuse('invalid', 'Moving columns across content controls would alter their scope')
    const moved = [...seats].sort((a, b) => position(a.column) - position(b.column))
    let expected = seats[0]?.column ?? 0
    for (const seat of moved) {
      if (position(seat.column) !== expected)
        return refuse('invalid', 'A moved column would split a merged cell or leave a gap')
      for (let k = 1; k < seat.wide; k++)
        if (position(seat.column + k) !== expected + k)
          return refuse('invalid', 'Move the entire merged cell without splitting its columns')
      expected += seat.wide
    }
    nextRows.push(mapCells(row, (cell, n) => [moved[n]?.cell ?? cell]))
  }
  const moved = ordered(columns, move)
  let at = 0
  const nextGrid = withChildren(
    grid,
    grid.children.map((c) => (typeof c === 'string' || c.name !== 'w:gridCol' ? c : (moved[at++] ?? c))),
  )
  const changed = withChildren(
    table,
    table.children.map((c) => (c === grid ? nextGrid : c)),
  )
  return mapRows(changed, (row, n) => [nextRows[n] ?? row])
}
