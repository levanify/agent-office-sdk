import { shownValue, type Cell, type Result, type Scalar } from './cell.ts'
import type { FormulaShape, FormulaShapes } from './formula-shape.ts'
import type { ColumnKey, RowKey } from './ids.ts'

type Owner = NonNullable<Cell['spilledFrom']>
const states: readonly Result['state'][] = ['calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']
const ownStyle = 1_024,
  mostOwners = 126,
  mostStyles = 1_000_000,
  stateBits = 8,
  apart = -1,
  calculatedMark = 1,
  savedMark = 2
function resultOf(state: number, value: Scalar): Result | undefined {
  const name = states[state - 1]
  return name === undefined
    ? undefined
    : name === 'missing'
      ? { state: name }
      : name === 'calculated' || name === 'saved'
        ? { state: name, value }
        : { state: name, lastKnown: value }
}

export interface TakesCells {
  readonly value: (column: ColumnKey, value: Scalar, style: number) => void
  readonly cell: (column: ColumnKey, cell: Cell) => void
  readonly formula?: (
    column: ColumnKey,
    shape: FormulaShape,
    value: Scalar,
    state: Result['state'] | undefined,
  ) => boolean
}
export class RowCells implements ReadonlyMap<ColumnKey, Cell> {
  #columns: ColumnKey[]
  readonly #values: Scalar[]
  readonly #marks: number[]
  readonly #owners: Owner[]
  readonly #whole: Map<ColumnKey, Cell>
  readonly #row: RowKey
  readonly #shapes: FormulaShapes
  #formulas: (FormulaShape | undefined)[] | undefined
  #sorted: boolean
  constructor(row: RowKey, shapes: FormulaShapes, from?: RowCells) {
    this.#row = row
    this.#shapes = from === undefined ? shapes : from.#shapes
    this.#formulas = from === undefined || from.#formulas === undefined ? undefined : [...from.#formulas]
    this.#columns = from === undefined ? [] : [...from.#columns]
    this.#values = from === undefined ? [] : [...from.#values]
    this.#marks = from === undefined ? [] : [...from.#marks]
    this.#owners = from === undefined ? [] : [...from.#owners]
    this.#whole = new Map(from === undefined ? [] : from.#whole)
    this.#sorted = from === undefined || from.#sorted
  }
  get size(): number {
    return this.#columns.length
  }
  #place(column: ColumnKey): number {
    const all = this.#columns,
      first = all[0]
    if (first === undefined || (this.#sorted && column > (all[all.length - 1] ?? 0))) return -1
    const near = column - first
    if (all[near] === column) return near
    if (!this.#sorted) return all.indexOf(column)
    let low = 0,
      high = all.length - 1
    while (low <= high) {
      const middle = (low + high) >> 1,
        here = all[middle] ?? 0
      if (here === column) return middle
      if (here < column) low = middle + 1
      else high = middle - 1
    }
    return -1
  }
  #cellAt(place: number, column: ColumnKey): Cell | undefined {
    const mark = this.#marks[place]
    if (mark === undefined) return undefined
    if (mark === apart) return this.#whole.get(column)
    const value = this.#values[place] ?? null,
      looks = mark % ownStyle,
      state = looks % stateBits,
      spilledFrom = this.#owners[(looks - state) / stateBits - 1],
      shape = this.#formulas?.[place]
    if (shape !== undefined)
      return {
        typed: null,
        rich: undefined,
        formula: shape.at(this.#row, column),
        result: resultOf(state, value),
        spilledFrom: undefined,
        style: (mark - looks) / ownStyle,
      }
    return {
      typed: spilledFrom === undefined ? value : null,
      rich: undefined,
      formula: undefined,
      result: spilledFrom === undefined ? undefined : resultOf(state, value),
      spilledFrom,
      style: (mark - looks) / ownStyle,
    }
  }
  #ownerNumber({ row, column }: Owner): number {
    const known = this.#owners.findIndex((o) => o.row === row && o.column === column)
    if (known >= 0) return known + 1
    return this.#owners.length < mostOwners ? this.#owners.push({ row, column }) : 0
  }
  #markOf({ typed, rich, formula, result, spilledFrom, style }: Cell): number {
    const known = result === undefined ? 0 : states.indexOf(result.state) + 1
    if (rich !== undefined || style >= mostStyles) return apart
    if (formula !== undefined) return typed === null && spilledFrom === undefined ? style * ownStyle + known : apart
    if (spilledFrom === undefined)
      return result !== undefined || (typeof typed === 'object' && typed !== null && 'picture' in typed)
        ? apart
        : style * ownStyle
    const owner = typed === null ? this.#ownerNumber(spilledFrom) : 0
    return owner === 0 ? apart : style * ownStyle + owner * stateBits + known
  }
  readonly get = (column: ColumnKey): Cell | undefined => this.#cellAt(this.#place(column), column)
  readonly has = (column: ColumnKey): boolean => this.#place(column) >= 0
  readonly put = (column: ColumnKey, cell: Cell, shape?: FormulaShape): void => {
    const known = this.#place(column),
      place = known < 0 ? this.#columns.length : known,
      mark = this.#markOf(cell)
    if (known < 0) {
      if (place > 0 && column < (this.#columns[place - 1] ?? 0)) this.#sorted = false
      this.#columns.push(column)
    } else if (this.#marks[place] === apart && mark !== apart) this.#whole.delete(column)
    if (mark === apart) this.#whole.set(column, cell)
    this.#marks[place] = mark
    this.#keepShape(place, mark === apart ? undefined : cell.formula, column, shape)
    this.#values[place] = mark === apart ? null : shownValue(cell)
  }
  #keepShape(place: number, formula: Cell['formula'], column: ColumnKey, shape?: FormulaShape): void {
    if (formula === undefined) {
      if (this.#formulas !== undefined) this.#formulas[place] = undefined
      return
    }
    this.#formulas ??= Array.from({ length: this.#columns.length }, () => undefined)
    this.#formulas[place] = shape ?? this.#shapes.of(formula, this.#row, column)
  }
  readonly shapeAt = (column: ColumnKey): FormulaShape | undefined => {
    const place = this.#place(column),
      formula = this.#marks[place] === apart ? this.#whole.get(column)?.formula : undefined
    return formula === undefined ? this.#formulas?.[place] : this.#shapes.of(formula, this.#row, column)
  }
  readonly putResult = (column: ColumnKey, result: Result | undefined): boolean => {
    const place = this.#place(column),
      mark = this.#marks[place]
    if (mark === undefined || mark === apart) return false
    const looks = mark % ownStyle,
      state = looks % stateBits
    if (looks === state && this.#formulas?.[place] === undefined) return true
    this.#marks[place] = mark - state + (result === undefined ? 0 : states.indexOf(result.state) + 1)
    this.#values[place] = result === undefined ? null : shownValue({ typed: null, result })
    return true
  }
  readonly walk = ({ value, cell, formula }: TakesCells): void => {
    const columns = this.#columns,
      places = this.#sorted
        ? undefined
        : Array.from(columns.keys()).sort((a, b) => (columns[a] ?? 0) - (columns[b] ?? 0))
    for (let i = 0; i < columns.length; i++) {
      const place = places?.[i] ?? i,
        column = columns[place],
        mark = this.#marks[place] ?? apart
      if (column === undefined) continue
      if (mark !== apart && mark % ownStyle === 0 && this.#formulas?.[place] === undefined) {
        value(column, this.#values[place] ?? null, mark / ownStyle)
        continue
      }
      const shape = mark === apart || formula === undefined ? undefined : this.#formulas?.[place]
      if (
        shape !== undefined &&
        formula?.(column, shape, this.#values[place] ?? null, states[(mark % stateBits) - 1]) === true
      )
        continue
      const its = this.#cellAt(place, column)
      if (its !== undefined) cell(column, its)
    }
  }
  readonly eachFormula = (take: (column: ColumnKey, shape: FormulaShape) => void): void => {
    if (this.#formulas === undefined && this.#whole.size === 0) return
    for (const column of this.#columns) {
      const shape = this.shapeAt(column)
      if (shape !== undefined) take(column, shape)
    }
  }
  readonly confirm = (column: ColumnKey): boolean => {
    const place = this.#place(column),
      mark = this.#marks[place]
    if (mark === undefined || mark === apart) return false
    if (mark % stateBits === savedMark) this.#marks[place] = mark - savedMark + calculatedMark
    return true
  }
  readonly delete = (column: ColumnKey): void => {
    const place = this.#place(column)
    if (place < 0) return
    this.#columns = this.#columns.toSpliced(place, 1)
    this.#values.splice(place, 1)
    this.#marks.splice(place, 1)
    this.#formulas?.splice(place, 1)
    this.#whole.delete(column)
  };
  *entries(): MapIterator<[ColumnKey, Cell]> {
    for (const column of this.#columns) {
      const cell = this.get(column)
      if (cell !== undefined) yield [column, cell]
    }
  }
  *values(): MapIterator<Cell> {
    for (const [, cell] of this.entries()) yield cell
  }
  keys(): MapIterator<ColumnKey> {
    return this.#columns.values()
  }
  [Symbol.iterator](): MapIterator<[ColumnKey, Cell]> {
    return this.entries()
  }
  forEach(take: (cell: Cell, column: ColumnKey, all: ReadonlyMap<ColumnKey, Cell>) => void): void {
    for (const [column, cell] of this) take(cell, column, this)
  }
}
export function walkCells(cells: ReadonlyMap<ColumnKey, Cell>, take: TakesCells): void {
  if (cells instanceof RowCells) cells.walk(take)
  else for (const [column, cell] of [...cells].sort(([a], [b]) => a - b)) take.cell(column, cell)
}
