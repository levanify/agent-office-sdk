import type { Element } from '@office/ooxml'
import type { Stretch } from '@office/draw/editor'
import type { PageCell } from '../layout/things-on-page.ts'
import { rowSpan } from '../model/cell-span.ts'
import type { DocReader } from '../model/doc.ts'
import { gridOf, rowsOf } from '../model/flow.ts'
import { readBlockId } from '../model/ids.ts'
import { allSeats, columnCount, columnLetters, seatOfCell } from '../model/table-grid.ts'
import { idOf, points } from '../model/tree.ts'
import type { LaidPages } from './page-source.ts'

export interface CellArea {
  readonly fromRow: number
  readonly toRow: number
  readonly fromColumn: number
  readonly toColumn: number
}
export interface InTable extends CellArea {
  readonly table: string
  readonly rows: number
  readonly columns: number
  readonly many: boolean
  readonly address: string
}
export const areaAddress = ({ fromRow, toRow, fromColumn, toColumn }: CellArea): string => {
  const first = `${columnLetters(fromColumn)}${fromRow + 1}`,
    last = `${columnLetters(toColumn)}${toRow + 1}`
  return first === last ? first : `${first}:${last}`
}

const pathTo = (doc: DocReader, block: string): readonly Element[] => {
  const id = readBlockId(block)
  return id === undefined ? [] : (doc.storyOf(id)?.pathTo(id) ?? [])
}
export function tableAround(doc: DocReader, { from, to }: Stretch): InTable | undefined {
  const first = pathTo(doc, from.block),
    last = from.block === to.block ? first : pathTo(doc, to.block),
    at = first.findLastIndex((e, i) => e.name === 'w:tbl' && last[i] !== undefined && idOf(last[i]) === idOf(e)),
    table = first[at],
    id = table === undefined ? undefined : idOf(table)
  const a = first.slice(at).find((e) => e.name === 'w:tc'),
    b = last.slice(at).find((e) => e.name === 'w:tc'),
    one = table === undefined || a === undefined ? undefined : seatOfCell(table, a),
    two = table === undefined || b === undefined ? undefined : seatOfCell(table, b)
  if (table === undefined || id === undefined || one === undefined || two === undefined) return undefined
  const bottom = one.row + rowSpan(table, one) - 1
  const other = one.cell === two.cell ? bottom : two.row + rowSpan(table, two) - 1
  const area = {
    fromRow: Math.min(one.row, two.row),
    toRow: Math.max(bottom, other),
    fromColumn: Math.min(one.column, two.column),
    toColumn: Math.max(one.column + one.wide, two.column + two.wide) - 1,
  }
  return {
    ...area,
    table: id,
    rows: rowsOf(table).length,
    columns: columnCount(table),
    many: one.cell !== two.cell,
    address: areaAddress(area),
  }
}
export function cellsIn(doc: DocReader, { table, fromRow, toRow, fromColumn, toColumn }: InTable): ReadonlySet<string> {
  const id = readBlockId(table),
    e = id === undefined ? undefined : doc.find(id)
  return new Set(
    (e === undefined ? [] : allSeats(e))
      .flat()
      .flatMap((s) =>
        s.row >= fromRow && s.row <= toRow && s.column <= toColumn && s.column + s.wide > fromColumn
          ? (idOf(s.cell) ?? [])
          : [],
      ),
  )
}
export function cellBeside(
  doc: DocReader,
  { table, many, fromRow, toRow, toColumn }: InTable,
  by: 1 | -1,
): Element | undefined {
  const id = readBlockId(table),
    e = id === undefined ? undefined : doc.find(id),
    seats = (e === undefined ? [] : allSeats(e)).flat().filter((s) => s.merge !== 'goes-on'),
    here = seats.findLastIndex((s) => s.row === (many ? toRow : fromRow) && s.column <= toColumn)
  return seats[here + by]?.cell
}
export const widthsIn = (doc: DocReader, table: string): readonly number[] => {
  const id = readBlockId(table),
    e = id === undefined ? undefined : doc.find(id)
  return e === undefined ? [] : gridOf(e).map((g) => points(g, 'w:w') ?? 0)
}

export const cellsOnPage = (laid: LaidPages, page: number): readonly PageCell[] => laid.cellsOn(page)
export interface Border {
  readonly table: string
  readonly column: number
  readonly x: number
}
export function borderAt(cells: readonly PageCell[], x: number, y: number, reach: number): Border | undefined {
  const found = cells.findLast(
    ({ frame }) => Math.abs(frame.x + frame.width - x) <= reach && y >= frame.y && y <= frame.y + frame.height,
  )
  return found === undefined
    ? undefined
    : { table: found.table, column: found.column + found.columns - 1, x: found.frame.x + found.frame.width }
}
