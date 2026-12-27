import { columnLetters } from '../model/address.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import { Range, type Block } from '../values/value.ts'
import type { CellNode, Spot } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'
import type { RustCells } from './rust-cells.ts'

export const roomFor = ({ at }: CellNode, block: Pick<Block, 'rows' | 'columns'>): Range =>
  new Range(at.sheet, at.row, at.column, at.row + block.rows - 1, at.column + block.columns - 1)
type Position = Pick<Spot, 'row' | 'column'>
function obstruction(cells: Cells, owner: CellNode, room: Range): Position | 'edge' | undefined {
  const sheet = cells.sheet(room.sheet)
  if (sheet === undefined || room.toRow > mostRows || room.toColumn > mostColumns) return 'edge'
  let first: Position | undefined
  const include = (point: Position) => {
    if (!first || point.row < first.row || (point.row === first.row && point.column < first.column)) first = point
  }
  if (!room.single)
    for (const area of [...sheet.parts.merges, ...sheet.parts.tables.map((t) => t.area)]) {
      const box = boxOfReference(sheet, { shape: 'range', area })
      if (
        !box ||
        box.fromRow > room.toRow ||
        box.toRow < room.fromRow ||
        box.fromColumn > room.toColumn ||
        box.toColumn < room.fromColumn
      )
        continue
      include({ row: Math.max(room.fromRow, box.fromRow), column: Math.max(room.fromColumn, box.fromColumn) })
    }
  cells.each(
    room,
    (node) => {
      if (node !== owner && (node.kind === 'typed' ? node.value !== null : node.owner !== owner)) include(node.at)
    },
    (value, row, column, isAsleep) => {
      if (isAsleep && cells.rust?.isOwned({ sheet: room.sheet, row, column }, owner) === true) return
      if (value !== null || isAsleep) include({ row, column })
    },
  )
  return first
}
export function isFree(cells: Cells, owner: CellNode, room: Range): boolean {
  return obstruction(cells, owner, room) === undefined
}
export function blockedAt(cells: Cells, owner: CellNode, size: Pick<Block, 'rows' | 'columns'>): string | undefined {
  const where = obstruction(cells, owner, roomFor(owner, size))
  return where === undefined || where === 'edge' ? undefined : columnLetters(where.column) + where.row
}
export function askWhereCovered(cells: Cells, rust: Pick<RustCells, 'askWhereCovered'>): void {
  for (let number = 0; number < cells.count; number++) {
    const sheet = cells.sheet(number)
    if (sheet === undefined) continue
    for (const area of [...sheet.parts.merges, ...sheet.parts.tables.map((t) => t.area)]) {
      const box = boxOfReference(sheet, { shape: 'range', area })
      if (box !== undefined)
        rust.askWhereCovered(new Range(number, box.fromRow, box.fromColumn, box.toRow, box.toColumn))
    }
  }
}
