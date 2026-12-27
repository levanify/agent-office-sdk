import { mostRows } from '../model/ids.ts'
import type { CellAt } from './rust-answers.ts'
import { columnsInSheet } from './sheet-cells.ts'

export class SleepingSpill {
  readonly sheet: number
  readonly row: number
  readonly column: number
  #rows = 1
  #columns = 1
  #count = 0
  constructor({ sheet, row, column }: CellAt) {
    this.sheet = sheet
    this.row = row
    this.column = column
  }
  get rows(): number {
    return this.#rows
  }
  get columns(): number {
    return this.#columns
  }
  get count(): number {
    return this.#count
  }
  add(row: number, column: number): void {
    this.#rows = Math.max(this.#rows, row - this.row + 1)
    this.#columns = Math.max(this.#columns, column - this.column + 1)
    this.#count++
  }
}
export class SleepingSpills {
  readonly #all = new Map<number, SleepingSpill>()
  add({ sheet, row, column }: CellAt, from: Pick<CellAt, 'row' | 'column'>): void {
    const key = (sheet * mostRows + from.row) * columnsInSheet + from.column,
      known = this.#all.get(key) ?? new SleepingSpill({ sheet, row: from.row, column: from.column })
    if (known.count === 0) this.#all.set(key, known)
    known.add(row, column)
  }
  take(): readonly SleepingSpill[] {
    const all = [...this.#all.values()]
    this.#all.clear()
    return all
  }
}
