import { RowOrder } from './row-order.ts'

export class RowLists {
  readonly #starts: number[] = []
  readonly #order: RowOrder
  constructor(codes: Int32Array, rows: Int32Array, lists: number) {
    const counts = new Int32Array(lists + 1), placed = new Int32Array(rows.length)
    for (const row of rows) { const next = (codes[row] ?? 0) + 1; counts[next] = (counts[next] ?? 0) + 1 }
    for (let i = 0; i <= lists; i++) { counts[i] = (counts[i] ?? 0) + (counts[i - 1] ?? 0); this.#starts.push(counts[i] ?? 0) }
    for (const row of rows) { const code = codes[row] ?? 0, place = counts[code] ?? 0; placed[place] = row; counts[code] = place + 1 }
    this.#order = new RowOrder(placed)
  }
  get size(): number { return this.#order.size }
  get rows(): RowOrder { return this.#order }
  from(code: number): number { return this.#starts[code] ?? 0 }
  to(code: number): number { return this.#starts[code + 1] ?? 0 }
  addList(): void { this.#starts.push(this.size) }
  insert(row: number, code: number): void { this.#order.insert(this.#order.firstRow(this.from(code), this.to(code), row), row); this.#move(code, 1) }
  remove(row: number, code: number): void { this.#order.remove(this.#order.firstRow(this.from(code), this.to(code), row)); this.#move(code, -1) }
  #move(code: number, by: number): void { for (let i = code + 1; i < this.#starts.length; i++) this.#starts[i] = (this.#starts[i] ?? 0) + by }
}
