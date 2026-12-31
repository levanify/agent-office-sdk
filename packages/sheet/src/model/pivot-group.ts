import { calendarOf, lower } from '@office/draw'
import type { Scalar } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import { PivotSum } from './pivot-measures.ts'
import type { Table } from './sheet-parts.ts'
import type { Pivot } from './pivot-parts.ts'
import type { SheetReader } from './workbook.ts'

export interface TableHere {
  readonly table: Table
  readonly sheet: SheetReader
}

export type Label = number | string | boolean | null
type Measure = Pivot['aggregate']
export interface PivotLine {
  readonly kind: 'item' | 'group' | 'subtotal' | 'grand'
  readonly path: readonly Label[]
}
export interface PivotAcross {
  readonly label: Label | undefined
  readonly value: number
}
export interface PivotReport {
  readonly ambiguousBlank: boolean
  readonly cells: readonly (readonly Scalar[])[]
  readonly sources: readonly (readonly (readonly RowKey[])[])[]
  readonly headings: number
  readonly labels: number
  readonly lines?: readonly PivotLine[]
  readonly across?: readonly PivotAcross[]
}
export const mostOutput = 10_000,
  mostInput = 100_000
export const key = (label: Label): Label => (typeof label === 'string' ? lower(label) : label)
export const labelOf = (label: Label): Label => label ?? '(blank)'
const rank = (v: Label): number => (v === null ? 3 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2)
export function compare(a: Label, b: Label): number {
  const byKind = rank(a) - rank(b)
  if (byKind !== 0) return byKind
  const first = key(a),
    second = key(b)
  return first === null || second === null || first === second ? 0 : first < second ? -1 : 1
}

export class Group {
  readonly #rows: RowKey[] = []
  #parts?: Map<ColumnKey, Group>
  addFields(row: RowKey, fields: ReadonlyMap<ColumnKey, Scalar>): void {
    this.#rows.push(row)
    this.#parts ??= new Map()
    for (const [field, value] of fields) {
      const group = this.#parts.get(field) ?? new Group()
      group.include(value)
      this.#parts.set(field, group)
    }
  }
  subtotal(field: ColumnKey, aggregate: Measure): Scalar {
    return this.#parts?.get(field)?.value(aggregate) ?? null
  }
  get rows(): readonly RowKey[] {
    return this.#rows
  }
  #count = 0
  #filled = 0
  readonly #sum = new PivotSum()
  #min = Infinity
  #max = -Infinity
  #error: Scalar = null
  add(row: RowKey, value: Scalar): void {
    this.#rows.push(row)
    this.include(value)
  }
  include(value: Scalar): void {
    if (value !== null) this.#filled++
    if (typeof value === 'object' && value !== null) this.#error ??= value
    if (typeof value !== 'number') return
    this.#count++
    this.#sum.include(value)
    this.#min = Math.min(this.#min, value)
    this.#max = Math.max(this.#max, value)
  }
  value(aggregate: Measure): Scalar {
    if (aggregate === 'count') return this.#filled
    if (aggregate === 'countNumbers') return this.#count
    if (this.#error !== null) return this.#error
    if (this.#count === 0) return null
    if (aggregate === 'min') return this.#min
    if (aggregate === 'max') return this.#max
    const total = this.#sum.total
    return Number.isFinite(total) ? (aggregate === 'sum' ? total : total / this.#count) : { error: '#NUM!' }
  }
}

export function groupedDate(value: Label, bucket: Pivot['rowDates'], date1904: boolean): Label | undefined {
  if (value === null || bucket === undefined || bucket === 'none') return value
  if (typeof value !== 'number' || value < 0 || !Number.isFinite(value)) return undefined
  const { year, month } = calendarOf(value, date1904)
  if (year > 9999) return undefined
  return bucket === 'monthOfYear'
    ? month
    : bucket === 'year'
      ? year
      : bucket === 'quarter'
        ? `${year} Q${Math.ceil(month / 3)}`
        : `${year}-${String(month).padStart(2, '0')}`
}
export type Axis = Label | symbol
