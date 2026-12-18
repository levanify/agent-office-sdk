import { RowOrder } from './row-order.ts'

export interface Span { readonly from: number; readonly to: number; readonly low: number; readonly high: number }
function sortedRows(numbers: Float64Array, rows: Int32Array): Int32Array {
  let sorted = true
  for (let i = 1; i < rows.length && sorted; i++) if ((numbers[rows[i - 1] ?? 0] ?? 0) > (numbers[rows[i] ?? 0] ?? 0)) sorted = false
  if (sorted) return rows
  const values = new Float64Array(rows.length), ranks = new Int32Array(rows.length)
  for (const [i, row] of rows.entries()) values[i] = numbers[row] ?? 0
  values.sort()
  let different = 0
  for (let i = 0; i < values.length; i++) if (i === 0 || values[i] !== values[different - 1]) values[different++] = values[i] ?? 0
  const starts = new Int32Array(different + 1), placed = new Int32Array(rows.length)
  for (const [i, row] of rows.entries()) {
    const value = numbers[row] ?? 0
    let low = 0, high = different - 1
    while (low < high) { const middle = low + high >> 1; if ((values[middle] ?? 0) < value) low = middle + 1; else high = middle }
    ranks[i] = low
    starts[low + 1] = (starts[low + 1] ?? 0) + 1
  }
  for (let i = 1; i <= different; i++) starts[i] = (starts[i] ?? 0) + (starts[i - 1] ?? 0)
  for (const [i, row] of rows.entries()) { const rank = ranks[i] ?? 0, place = starts[rank] ?? 0; placed[place] = row; starts[rank] = place + 1 }
  return placed
}
export class NumberOrder {
  #numbers: Float64Array
  readonly #order: RowOrder
  constructor(numbers: Float64Array, rows: Int32Array) { this.#numbers = numbers; this.#order = new RowOrder(sortedRows(numbers, rows)) }
  get size(): number { return this.#order.size }
  get rows(): RowOrder { return this.#order }
  of(row: number): number { return this.#numbers[row] ?? 0 }
  at(place: number): number { return this.of(this.#order.at(place)) }
  widen(numbers: Float64Array): void { this.#numbers = numbers }
  below(value: number): number { return this.#order.first(0, this.size, (row) => this.of(row) >= value) }
  upTo(value: number): number { return this.#order.first(0, this.size, (row) => this.of(row) > value) }
  span(from: number, to: number): Span { return { from, to, low: this.at(from), high: this.at(to - 1) } }
  insert(row: number, value: number): void {
    this.#order.insert(this.#order.firstRow(this.below(value), this.upTo(value), row), row)
  }
  remove(row: number): void { const value = this.of(row); this.#order.remove(this.#order.firstRow(this.below(value), this.upTo(value), row)) }
}
