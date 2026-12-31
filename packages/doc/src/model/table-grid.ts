import { Schema } from 'effect'
import { child, type Element } from '@office/ooxml'
import { cellsOf, gridOf, rowsOf } from './flow.ts'
import { BlockId } from './ids.ts'
import { idOf, switchOf, valueOf, wholeOf } from './tree.ts'

const widest = 1_000
export interface Seat {
  readonly cell: Element
  readonly row: number
  readonly column: number
  readonly wide: number
  readonly merge: 'none' | 'start' | 'goes-on'
}
export function seatsOf(row: Element, at: number): readonly Seat[] {
  let column = Math.min(widest, wholeOf(valueOf(child(row, 'w:trPr'), 'w:gridBefore')) ?? 0)
  return cellsOf(row).map((cell) => {
    const p = child(cell, 'w:tcPr'),
      wide = Math.max(1, Math.min(widest - column, wholeOf(valueOf(p, 'w:gridSpan')) ?? 1)),
      merge = child(p, 'w:vMerge'),
      seat: Seat = {
        cell,
        row: at,
        column,
        wide,
        merge: merge === undefined ? 'none' : merge.attributes['w:val'] === 'restart' ? 'start' : 'goes-on',
      }
    column += wide
    return seat
  })
}
export const isCovered = ({ merge, row }: Pick<Seat, 'merge' | 'row'>): boolean => merge === 'goes-on' && row > 0
export const isHiddenRow = (row: Element): boolean => switchOf(child(row, 'w:trPr'), 'w:hidden') === true
export const allSeats = (table: Element): readonly (readonly Seat[])[] => rowsOf(table).map(seatsOf)
export function seatOfCell(table: Element, cell: Element): Seat | undefined {
  const id = idOf(cell),
    rows = rowsOf(table),
    at = rows.findIndex((row) => cellsOf(row).some((c) => c === cell || (id !== undefined && idOf(c) === id))),
    row = rows[at]
  return row === undefined
    ? undefined
    : seatsOf(row, at).find((s) => s.cell === cell || (id !== undefined && idOf(s.cell) === id))
}
export function startOf(table: Element, row: number, column: number): number | undefined {
  const rows = allSeats(table)
  let at = row
  while (at >= 0 && rows[at]?.find((s) => s.column === column)?.merge === 'goes-on') at--
  return at < 0 ? undefined : at
}
export const columnCount = (table: Element): number =>
  allSeats(table).reduce(
    (most, row) => Math.max(most, (row.at(-1)?.column ?? -1) + (row.at(-1)?.wide ?? 0)),
    gridOf(table).length,
  )
export function columnIds(table: Element): readonly BlockId[] {
  const known = gridOf(table).map((g) => idOf(g)),
    own = idOf(table) ?? 'k_0'
  return Array.from(
    { length: columnCount(table) },
    (_, i) => known[i] ?? Schema.decodeUnknownSync(BlockId)(`${own}G${i}`),
  )
}
export function columnLetters(index: number): string {
  let left = index + 1,
    out = ''
  while (left > 0) {
    out = String.fromCharCode(65 + ((left - 1) % 26)) + out
    left = Math.floor((left - 1) / 26)
  }
  return out
}
export const columnNumber = (letters: string): number =>
  letters
    .toUpperCase()
    .split('')
    .reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1
export function cellNamed(table: Element, letters: string, number: number): Element | undefined {
  const row = rowsOf(table)[number - 1],
    column = columnNumber(letters)
  return row === undefined
    ? undefined
    : seatsOf(row, number - 1).find((s) => column >= s.column && column < s.column + s.wide)?.cell
}
