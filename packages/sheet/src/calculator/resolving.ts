import type { Reference } from '../model/cell.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import { Range, Several, failures, type Value } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'

export interface Move {
  readonly down: number
  readonly right: number
}
export function referencesOf(cells: Cells, { program, at }: CellNode): readonly Value[] {
  if (program?.shape === undefined) return program?.given ?? []
  const found: Value[] = []
  for (const part of program.shape.partsAt(at.rowKey, at.columnKey))
    if (typeof part !== 'string') found.push(resolved(cells, part, at.sheet))
  return found
}
export function resolved(cells: Cells, reference: Reference, own: number, by?: Move): Value {
  const first = reference.sheet === undefined ? own : cells.numberOf(reference.sheet),
    last = reference.lastSheet === undefined ? first : cells.numberOf(reference.lastSheet)
  if (first === undefined || last === undefined) return failures.reference
  if (first === last) return on(cells, reference, first, by)
  const ranges: Range[] = []
  for (let sheet = Math.min(first, last); sheet <= Math.max(first, last); sheet++) {
    const range = on(cells, reference, first, by, sheet)
    if (range instanceof Range) ranges.push(range)
    else return range
  }
  return new Several(ranges)
}
function on(
  cells: Cells,
  reference: Reference,
  sheet: number,
  by: Move | undefined,
  target = sheet,
): Range | typeof failures.reference {
  const its = cells.sheet(sheet),
    box = its === undefined ? undefined : boxOfReference(its, reference)
  if (box === undefined) return failures.reference
  const { shape, fixed } = reference,
    wrap = (n: number, move: number, most: number): number => ((((n + move - 1) % most) + most) % most) + 1
  const row = (n: number, still: boolean): number =>
      by === undefined || still || shape === 'columns' ? n : wrap(n, by.down, mostRows),
    column = (n: number, still: boolean): number =>
      by === undefined || still || shape === 'rows' ? n : wrap(n, by.right, mostColumns)
  const a = row(box.fromRow, fixed.fromRow),
    c = column(box.fromColumn, fixed.fromColumn)
  if (shape === 'cell')
    return new Range(target, a, c, a, c, by === undefined ? (cells.wanted(target, a, c)?.at.id ?? -1) : -1)
  const b = row(box.toRow, fixed.toRow),
    d = column(box.toColumn, fixed.toColumn)
  return new Range(target, Math.min(a, b), Math.min(c, d), Math.max(a, b), Math.max(c, d))
}
