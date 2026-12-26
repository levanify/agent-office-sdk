import { shownValue, type Cell } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { steps, type CellNode } from './cell-node.ts'

export const wakingKind = (shape: FormulaShape | undefined): 'shown' | 'spilling' | 'plain' =>
  shape === undefined ? 'shown' : shape.kind === 'dynamic' ? 'spilling' : 'plain'
export const isPlain = (cell: Cell): boolean => cell.formula === undefined && cell.spilledFrom === undefined
export const holdsSomething = (cell: Cell): boolean =>
  cell.typed !== null || cell.formula !== undefined || cell.result !== undefined || cell.spilledFrom !== undefined
export function load(node: CellNode, cell: Cell | undefined): void {
  node.value = shownValue(cell)
  node.state = cell?.result?.state ?? 'none'
  node.step = steps.done
  node.relies = false
  if (cell?.spilledFrom !== undefined) {
    node.kind = 'shown'
    return
  }
  switch (cell?.formula?.kind) {
    case undefined:
      node.kind = 'typed'
      node.state = 'none'
      return
    case 'plain':
      node.kind = 'plain'
      return
    case 'array':
      node.kind = 'block'
      return
    case 'dynamic':
      node.kind = 'spilling'
      return
    case 'data_table':
      node.kind = 'data table'
  }
}
export const placeIn = (
  sheet: SheetReader,
  from: { readonly row: RowKey; readonly column: ColumnKey },
): { readonly row: number; readonly column: number } | undefined => {
  const row = sheet.rows.positionOf(from.row),
    column = sheet.columns.positionOf(from.column)
  return row === undefined || column === undefined ? undefined : { row, column }
}
