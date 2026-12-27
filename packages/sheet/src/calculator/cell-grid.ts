import type { Scalar } from '../model/cell.ts'

const spare = 8
export const onlyValue = -1
export const asleep = -2
export class CellGrid {
  readonly #rows: (Int32Array | undefined)[] = []
  readonly #values: (Scalar[] | undefined)[] = []
  #filled: number[] = []
  #sorted = true
  #width = 0
  get height(): number {
    return this.filledRows.at(-1) ?? 0
  }
  get width(): number {
    return this.#width
  }
  get filledRows(): readonly number[] {
    if (!this.#sorted) {
      this.#filled.sort((a, b) => a - b)
      this.#sorted = true
    }
    return this.#filled
  }
  at(row: number, column: number): number {
    return this.#rows[row]?.[column] ?? 0
  }
  row(row: number): Int32Array | undefined {
    return this.#rows[row]
  }
  valuesIn(row: number): readonly Scalar[] | undefined {
    return this.#values[row]
  }
  valueAt(row: number, column: number): Scalar {
    return this.#values[row]?.[column] ?? null
  }
  putValue(row: number, column: number, value: Scalar): void {
    this.put(row, column, onlyValue)
    ;(this.#values[row] ??= [])[column] = value
  }
  put(row: number, column: number, id: number): void {
    let line = this.#rows[row]
    if (line === undefined) {
      line = new Int32Array(Math.max(this.#width, column) + spare)
      if (this.#filled.length > 0 && row < (this.#filled.at(-1) ?? 0)) this.#sorted = false
      this.#filled.push(row)
    } else if (column >= line.length) {
      const wider = new Int32Array(column + spare)
      wider.set(line)
      line = wider
    }
    this.#rows[row] = line
    line[column] = id
    if (column > this.#width) this.#width = column
  }
  firstFrom(row: number): number {
    const rows = this.filledRows
    let low = 0,
      high = rows.length
    while (low < high) {
      const middle = (low + high) >> 1
      if ((rows[middle] ?? 0) < row) low = middle + 1
      else high = middle
    }
    return low
  }
}
