import type { Reference, Scalar } from '../model/cell.ts'
import { mostColumns, mostRows } from '../model/ids.ts'
import { Range, Several, failures, rangesIn, type Value } from '../values/value.ts'
import type { References } from './call.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import type { CellNode } from './cell-node.ts'
import type { Cells } from './cells.ts'
import { boxOfReference } from './formula-reference.ts'

export interface Move {
  readonly down: number
  readonly right: number
}
export function referencesOf(cells: Cells, node: CellNode): readonly Value[] {
  const { program } = node
  if (program?.shape === undefined) return program?.given ?? []
  const found: Value[] = []
  for (let i = 0; i < program.shape.references; i++) found.push(referenceOf(cells, program.shape, node, i))
  return found
}
export function readsOf(
  cells: Cells,
  node: CellNode,
  take: { readonly one: (node: CellNode) => void; readonly many: (range: Range) => void },
): void {
  const { program } = node,
    shape = program?.shape
  const over = (value: Value): void => {
    for (const range of rangesIn([value])) {
      if (range.cell <= 0) take.many(range)
      else {
        const one = cells.node(range.cell)
        if (one !== undefined) take.one(one)
      }
    }
  }
  if (shape === undefined) {
    for (const value of program?.given ?? []) over(value)
    return
  }
  for (let i = 0; i < shape.references; i++) {
    const cell = shape.cellAt(i),
      place = cell < 0 ? undefined : placeOf(cells, shape, node, cell),
      found = place === undefined ? undefined : cells.wanted(place.sheet, place.row, place.column)
    if (found !== undefined) take.one(found)
    else if (cell < 0 || place !== undefined) over(referenceOf(cells, shape, node, i))
  }
}
interface Placed {
  readonly sheet: number
  readonly row: number
  readonly column: number
}
function placeOf(cells: Cells, shape: FormulaShape, node: CellNode, cell: number): Placed | undefined {
  const named = shape.sheetFrom(cell),
    sheet = named === undefined ? node.sheet : cells.numberOf(named),
    on = sheet === undefined ? undefined : cells.sheet(sheet),
    row = on?.rows.positionOf(shape.rowFrom(cell, node.rowKey)),
    column = on?.columns.positionOf(shape.columnFrom(cell, node.columnKey))
  return sheet === undefined || row === undefined || column === undefined ? undefined : { sheet, row, column }
}
export class ReferencesOf implements References {
  readonly #cells: Cells
  readonly #node: CellNode
  readonly #read: (node: CellNode) => Scalar
  constructor(cells: Cells, node: CellNode, read: (node: CellNode) => Scalar) {
    this.#read = read
    this.#cells = cells
    this.#node = node
  }
  at(place: number): Value | undefined {
    const { program } = this.#node
    return program?.shape === undefined
      ? program?.given?.[place]
      : referenceOf(this.#cells, program.shape, this.#node, place)
  }
  one(place: number): Scalar | undefined {
    const node = this.#node,
      shape = node.program?.shape,
      cell = shape?.cellAt(place) ?? -1
    if (shape === undefined || cell < 0) return undefined
    const spot = placeOf(this.#cells, shape, node, cell)
    if (spot === undefined) return failures.reference
    const { sheet, row, column } = spot
    const plain = this.#cells.plain(sheet, row, column)
    if (plain !== undefined) return plain
    const found = this.#cells.at(sheet, row, column)
    return found === undefined ? null : this.#read(found)
  }
}
function referenceOf(cells: Cells, shape: FormulaShape, node: CellNode, place: number): Value {
  const cell = shape.cellAt(place)
  if (cell < 0) {
    const reference = shape.referenceAt(place, node.rowKey, node.columnKey)
    return reference === undefined ? failures.reference : resolved(cells, reference, node.sheet)
  }
  const at = placeOf(cells, shape, node, cell)
  if (at === undefined) return failures.reference
  const { sheet, row, column } = at
  return new Range(sheet, row, column, row, column, cells.wanted(sheet, row, column)?.id ?? -1)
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
