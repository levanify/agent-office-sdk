import type { ColumnKey, RowKey } from './ids.ts'

export interface RowsTouched {
  readonly turn: number
  readonly sizes: boolean
  readonly rows: readonly RowKey[] | undefined
}
export interface SheetMoment {
  readonly turn: number
  readonly axes: string
}
export interface ColumnsTouched {
  readonly now: SheetMoment
  readonly columns: readonly ColumnKey[] | undefined
}
