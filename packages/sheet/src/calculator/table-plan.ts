import type { Cell } from '../model/cell.ts'
import { mostColumns } from '../model/ids.ts'
import { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'
import { referencesOf } from './resolving.ts'
import type { Ripple } from './ripple.ts'

const mostWork = 3_000_000,
  tableInputs = /^TABLE\((.?),(.?)\)$/
export interface TablePlan {
  readonly by: 'both' | 'row' | 'column'
  readonly rows: number
  readonly columns: number
  readonly trials: number
  readonly inputs: readonly CellNode[]
  readonly reached: readonly CellNode[]
  readonly across: readonly (CellNode | undefined)[]
  readonly down: readonly (CellNode | undefined)[]
  readonly corner: CellNode | undefined
}
function inputsOf(formula: Cell['formula']): TablePlan['by'] | undefined {
  const text = formula?.parts.map((p) => (typeof p === 'string' ? p : '$')).join('') ?? '',
    found = tableInputs.exec(text)
  return found === null
    ? undefined
    : found[1] !== '' && found[2] !== ''
      ? 'both'
      : found[1] !== ''
        ? 'row'
        : found[2] !== ''
          ? 'column'
          : undefined
}
export function tableEdges(cells: Cells, owner: CellNode): readonly Range[] {
  const sheet = cells.sheet(owner.at.sheet),
    area = cells.cellOf(owner)?.formula?.area,
    box = sheet === undefined || area === undefined ? undefined : boxOfReference(sheet, { shape: 'range', area })
  if (box === undefined) return []
  const row = Math.max(1, box.fromRow - 1),
    column = Math.max(1, box.fromColumn - 1)
  return [
    new Range(owner.at.sheet, row, column, row, Math.min(box.toColumn, mostColumns)),
    new Range(owner.at.sheet, row, column, box.toRow, column),
  ]
}
export function reachedFrom(ripple: Ripple, inputs: readonly CellNode[]): readonly CellNode[] {
  const found: CellNode[] = []
  ripple.from(inputs, (node) => {
    found.push(node)
  })
  return found
}
export function inputsAt(cells: Cells, owner: CellNode): readonly CellNode[] {
  const by = inputsOf(cells.cellOf(owner)?.formula),
    [first, second] = referencesOf(cells, owner).flatMap((r) => (r instanceof Range ? [r] : []))
  return [...(first === undefined ? [] : [first]), ...(by === 'both' && second !== undefined ? [second] : [])].flatMap(
    (r) => cells.filled(r.sheet, r.fromRow, r.fromColumn) ?? [],
  )
}
export type TableLayout = Omit<TablePlan, 'reached'>
export const mostReached = (trials: number, unlimited: boolean): number | undefined =>
  unlimited ? undefined : mostWork / trials
export function layoutOf(cells: Cells, owner: CellNode): TableLayout | undefined {
  const [top, left] = tableEdges(cells, owner),
    by = inputsOf(cells.cellOf(owner)?.formula),
    inputs = inputsAt(cells, owner),
    { sheet, row, column } = owner.at
  if (top === undefined || left === undefined || by === undefined || row < 2 || column < 2) return undefined
  const rows = left.toRow - row + 1,
    columns = top.toColumn - column + 1,
    line = (count: number, node: (i: number) => CellNode | undefined): readonly (CellNode | undefined)[] =>
      Array.from({ length: count }, (_, i) => node(i))
  if (inputs.length !== (by === 'both' ? 2 : 1)) return undefined
  return {
    by,
    rows,
    columns,
    trials: by === 'both' ? rows * columns : by === 'row' ? columns : rows,
    inputs,
    across: line(columns, (i) => cells.at(sheet, row - 1, column + i)),
    down: line(rows, (i) => cells.at(sheet, row + i, column - 1)),
    corner: cells.at(sheet, row - 1, column - 1),
  }
}
export function planOf(cells: Cells, ripple: Ripple, owner: CellNode, unlimited = false): TablePlan | undefined {
  const layout = layoutOf(cells, owner),
    reached = layout && ripple.within(layout.inputs, mostReached(layout.trials, unlimited))
  return layout === undefined || reached === undefined ? undefined : { ...layout, reached }
}
