import type { Box } from '../model/address.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'

export interface Limit { readonly at: FormatRule['stops'][number]['at']; readonly value: number | undefined; readonly inclusive: boolean }
export const keyOf = (value: Scalar): string | undefined => (value === null || value === '' ? undefined : typeof value === 'object' ? `e${value.error}` : typeof value === 'string' ? `s${value.toLowerCase()}` : `${typeof value === 'number' ? 'n' : 'b'}${String(value)}`)

export class RuleValues {
  readonly #numbers: Float64Array
  readonly #counts: ReadonlyMap<string, number>
  readonly #sum: number
  constructor(sheet: SheetReader, boxes: readonly Box[]) {
    const numbers: number[] = [], counts = new Map<string, number>()
    let sum = 0
    for (const value of valuesIn(sheet, boxes)) {
      const key = keyOf(value)
      if (key !== undefined) counts.set(key, (counts.get(key) ?? 0) + 1)
      if (typeof value === 'number') { numbers.push(value); sum += value }
    }
    this.#numbers = Float64Array.from(numbers).sort()
    this.#counts = counts
    this.#sum = sum
  }
  get least(): number { return this.#numbers[0] ?? 0 }
  get most(): number { return this.#numbers.at(-1) ?? 0 }
  get average(): number | undefined { return this.#numbers.length === 0 ? undefined : this.#sum / this.#numbers.length }
  get spread(): number {
    const { average } = this, count = this.#numbers.length
    if (average === undefined || count < 2) return 0
    return Math.sqrt(this.#numbers.reduce((all, n) => all + (n - average) * (n - average), 0) / (count - 1))
  }
  readonly times = (value: Scalar): number => { const key = keyOf(value); return key === undefined ? 0 : this.#counts.get(key) ?? 0 }
  readonly edge = (rank: number, percent: boolean, bottom: boolean): number | undefined => {
    const count = this.#numbers.length, taken = Math.min(count, percent ? Math.max(1, Math.floor(count * rank / 100)) : rank)
    return count === 0 || taken < 1 ? undefined : this.#numbers[bottom ? taken - 1 : count - taken]
  }
  readonly percentile = (share: number): number => {
    const place = Math.min(1, Math.max(0, share)) * (this.#numbers.length - 1), below = Math.floor(place), low = this.#numbers[below] ?? 0
    return low + ((this.#numbers[Math.min(below + 1, this.#numbers.length - 1)] ?? low) - low) * (place - below)
  }
  readonly placeOf = (limit: Limit): number => {
    const { at, value = 0 } = limit, { least, most } = this
    switch (at) {
      case 'min': return least
      case 'max': return most
      case 'percent': return least + (most - least) * value / 100
      case 'percentile': return this.percentile(value / 100)
      case 'num': case 'formula': return value
    }
  }
}
function* valuesIn(sheet: SheetReader, boxes: readonly Box[]): Generator<Scalar> {
  for (const box of boxes) {
    const few = box.toRow - box.fromRow < sheet.filledRows.size, rows = few ? Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i) => sheet.rows.keyAt(box.fromRow + i)) : sheet.filledRows.keys()
    for (const row of rows) {
      const at = row === undefined ? undefined : sheet.rows.positionOf(row), cells = row === undefined ? undefined : sheet.cellsIn(row)
      if (cells === undefined || at === undefined || at < box.fromRow || at > box.toRow) continue
      for (const [column, cell] of cells) {
        const place = sheet.columns.positionOf(column)
        if (place !== undefined && place >= box.fromColumn && place <= box.toColumn) yield shownValue(cell)
      }
    }
  }
}
