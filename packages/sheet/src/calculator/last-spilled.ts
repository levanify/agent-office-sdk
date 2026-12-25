import { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'

export function lastSpilled(from: Range, node: CellNode, cells: Cells, spend: (work: number) => void): Range {
  const { sheet, fromRow, fromColumn } = from,
    shows = (row: number, column: number): boolean => cells.at(sheet, row, column)?.owner === node
  let row = fromRow,
    column = fromColumn
  while (shows(row + 1, fromColumn)) row++
  while (shows(fromRow, column + 1)) column++
  spend((row - fromRow + column - fromColumn) / 8)
  return new Range(sheet, fromRow, fromColumn, row, column)
}
