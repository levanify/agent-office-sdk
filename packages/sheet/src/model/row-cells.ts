import { shownValue, type Cell, type Result, type Scalar } from './cell.ts'
import type { ColumnKey } from './ids.ts'

type Owner = NonNullable<Cell['spilledFrom']>
const states: readonly Result['state'][] = ['calculated', 'saved', 'may_be_old', 'out_of_date', 'missing']
const ownStyle = 1_024,
  mostOwners = 126,
  mostStyles = 1_000_000,
  stateBits = 8,
  apart = -1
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

export class RowCells implements ReadonlyMap<ColumnKey, Cell> {
  #columns: ColumnKey[]
  readonly #values: Scalar[]
  readonly #marks: number[]
  readonly #owners: Owner[]
  readonly #whole: Map<ColumnKey, Cell>
  #sorted: boolean
  constructor(from?: RowCells) {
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
    if (first === undefined) return -1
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
      spilledFrom = this.#owners[(looks - state) / stateBits - 1]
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
    if (formula !== undefined || rich !== undefined || style >= mostStyles) return apart
    if (spilledFrom === undefined)
      return result !== undefined || (typeof typed === 'object' && typed !== null && 'picture' in typed)
        ? apart
        : style * ownStyle
    const owner = typed === null ? this.#ownerNumber(spilledFrom) : 0
    return owner === 0
      ? apart
      : style * ownStyle + owner * stateBits + (result === undefined ? 0 : states.indexOf(result.state) + 1)
  }
  readonly get = (column: ColumnKey): Cell | undefined => this.#cellAt(this.#place(column), column)
  readonly has = (column: ColumnKey): boolean => this.#place(column) >= 0
  readonly put = (column: ColumnKey, cell: Cell): void => {
    const known = this.#place(column),
      place = known < 0 ? this.#columns.length : known,
      mark = this.#markOf(cell)
    if (known < 0) {
      if (place > 0 && column < (this.#columns[place - 1] ?? 0)) this.#sorted = false
      this.#columns.push(column)
    } else if (this.#marks[place] === apart && mark !== apart) this.#whole.delete(column)
    if (mark === apart) this.#whole.set(column, cell)
    this.#marks[place] = mark
    this.#values[place] = mark === apart ? null : shownValue(cell)
  }
  readonly delete = (column: ColumnKey): void => {
    const place = this.#place(column)
    if (place < 0) return
    this.#columns = this.#columns.toSpliced(place, 1)
    this.#values.splice(place, 1)
    this.#marks.splice(place, 1)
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
