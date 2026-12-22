import type { Box } from '../model/address.ts'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'

export interface Limit {
  readonly at: FormatRule['stops'][number]['at']
  readonly value: number | undefined
  readonly inclusive: boolean
}
export const keyOf = (value: Scalar): string | undefined =>
  value === null || value === ''
    ? undefined
    : typeof value === 'object'
      ? `e${value.error}`
      : typeof value === 'string'
        ? `s${value.toLowerCase()}`
        : `${typeof value === 'number' ? 'n' : 'b'}${String(value)}`

export class RuleValues {
  readonly #sheet: SheetReader
  readonly #boxes: readonly Box[]
  readonly #numbers: Float64Array
  readonly #sum: number
  #counts: ReadonlyMap<string, number> | undefined
  constructor(sheet: SheetReader, boxes: readonly Box[]) {
    const numbers: number[] = []
    let sum = 0
    eachValue(sheet, boxes, (value) => {
      if (typeof value === 'number') {
        numbers.push(value)
        sum += value
      }
    })
    this.#sheet = sheet
    this.#boxes = boxes
    this.#numbers = Float64Array.from(numbers).sort()
    this.#sum = sum
  }
  #counted(): ReadonlyMap<string, number> {
    const counts = new Map<string, number>()
    eachValue(this.#sheet, this.#boxes, (value) => {
      const key = keyOf(value)
      if (key !== undefined) counts.set(key, (counts.get(key) ?? 0) + 1)
    })
    return counts
  }
  get least(): number {
    return this.#numbers[0] ?? 0
  }
  get most(): number {
    return this.#numbers.at(-1) ?? 0
  }
  get average(): number | undefined {
    return this.#numbers.length === 0 ? undefined : this.#sum / this.#numbers.length
  }
  get spread(): number {
    const { average } = this,
      count = this.#numbers.length
    if (average === undefined || count < 2) return 0
    return Math.sqrt(this.#numbers.reduce((all, n) => all + (n - average) * (n - average), 0) / (count - 1))
  }
  readonly times = (value: Scalar): number => {
    const key = keyOf(value)
    return key === undefined ? 0 : ((this.#counts ??= this.#counted()).get(key) ?? 0)
  }
  readonly edge = (rank: number, percent: boolean, bottom: boolean): number | undefined => {
    const count = this.#numbers.length,
      taken = Math.min(count, percent ? Math.max(1, Math.floor((count * rank) / 100)) : rank)
    return count === 0 || taken < 1 ? undefined : this.#numbers[bottom ? taken - 1 : count - taken]
  }
  readonly percentile = (share: number): number => {
    const place = Math.min(1, Math.max(0, share)) * (this.#numbers.length - 1),
      below = Math.floor(place),
      low = this.#numbers[below] ?? 0
    return low + ((this.#numbers[Math.min(below + 1, this.#numbers.length - 1)] ?? low) - low) * (place - below)
  }
  readonly placeOf = (limit: Limit): number => {
    const { at, value = 0 } = limit,
      { least, most } = this
    switch (at) {
      case 'min':
        return least
      case 'max':
        return most
      case 'percent':
        return least + ((most - least) * value) / 100
      case 'percentile':
        return this.percentile(value / 100)
      case 'num':
      case 'formula':
        return value
    }
  }
}
const fewColumns = 64
function eachValue(sheet: SheetReader, boxes: readonly Box[], take: (value: Scalar) => void): void {
  const { rows, columns, filledRows } = sheet
  for (const box of boxes) {
    const width = box.toColumn - box.fromColumn + 1,
      wanted =
        width > fewColumns
          ? undefined
          : Array.from({ length: width }, (_, i) => columns.keyAt(box.fromColumn + i)).filter(
              (key) => key !== undefined,
            )
    const within = (cells: ReadonlyMap<ColumnKey, Cell>): void => {
      if (wanted !== undefined && wanted.length < cells.size) {
        for (const column of wanted) {
          const cell = cells.get(column)
          if (cell !== undefined) take(shownValue(cell))
        }
        return
      }
      for (const [column, cell] of cells) {
        const place = columns.positionOf(column)
        if (place !== undefined && place >= box.fromColumn && place <= box.toColumn) take(shownValue(cell))
      }
    }
    if (box.toRow - box.fromRow < filledRows.size)
      for (let at = box.fromRow; at <= box.toRow; at++) {
        const row = rows.keyAt(at),
          cells = row === undefined ? undefined : sheet.cellsIn(row)
        if (cells !== undefined) within(cells)
      }
    else
      for (const [row, cells] of filledRows) {
        const at = rows.positionOf(row)
        if (at !== undefined && at >= box.fromRow && at <= box.toRow) within(cells)
      }
  }
}
