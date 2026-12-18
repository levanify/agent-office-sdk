const roomToGrow = 1.25, spare = 64
const roomFor = (rows: number): number => Math.ceil(rows * roomToGrow) + spare

export class RowOrder {
  #rows: Int32Array
  #size: number
  constructor(rows: Int32Array, size = rows.length) { this.#rows = rows; this.#size = size }
  get size(): number { return this.#size }
  at(place: number): number { return this.#rows[place] ?? 0 }
  part(from: number, to: number): Int32Array { return this.#rows.subarray(from, to) }
  first(from: number, to: number, fits: (row: number) => boolean): number {
    let low = from, high = to
    while (low < high) { const middle = low + high >> 1; if (fits(this.at(middle))) high = middle; else low = middle + 1 }
    return low
  }
  firstRow(from: number, to: number, row: number): number {
    let low = from, high = to
    while (low < high) { const middle = low + high >> 1; if (this.at(middle) >= row) high = middle; else low = middle + 1 }
    return low
  }
  insert(place: number, row: number): void {
    if (this.#size === this.#rows.length) { const wider = new Int32Array(roomFor(this.#size)); wider.set(this.#rows); this.#rows = wider }
    this.#rows.copyWithin(place + 1, place, this.#size)
    this.#rows[place] = row
    this.#size++
  }
  remove(place: number): void {
    this.#rows.copyWithin(place, place + 1, this.#size)
    this.#size--
  }
}
