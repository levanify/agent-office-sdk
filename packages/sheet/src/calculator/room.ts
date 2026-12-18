import type { Box } from '../model/address.ts'
import type { Area } from '../model/cell.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { Range, type Block } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'

export const roomFor = ({ at }: CellNode, block: Pick<Block, 'rows' | 'columns'>): Range => new Range(at.sheet, at.row, at.column, at.row + block.rows - 1, at.column + block.columns - 1)
export function isFree(cells: Cells, owner: CellNode, room: Range): boolean {
  const sheet = cells.sheet(room.sheet)
  if (sheet === undefined || room.toRow > mostRows || room.toColumn > mostColumns) return false
  if (!room.single && [...sheet.parts.merges, ...sheet.parts.tables.map((t) => t.area)].some((area) => meets(sheet, area, room))) return false
  let free = true
  cells.each(room, (node) => { if (node !== owner && (node.kind === 'typed' ? node.value !== null : node.owner !== owner)) free = false })
  return free
}
function meets(sheet: SheetReader, area: Area, room: Box): boolean {
  const box = boxOfReference(sheet, { shape: 'range', area })
  return box !== undefined && box.fromRow <= room.toRow && box.toRow >= room.fromRow && box.fromColumn <= room.toColumn && box.toColumn >= room.fromColumn
}
