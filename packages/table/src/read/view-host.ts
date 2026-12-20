import type { Refusal, SessionEvent } from '@office/core'
import type { TableReader } from '../model/records.ts'

export interface ViewChange { readonly table: string; readonly record: string; readonly field: string; readonly display: string | null }
export interface ViewHost {
  readonly current: (id: string) => TableReader | Refusal
  readonly revision: () => number
  readonly patch: (revision: number, changes: readonly ViewChange[]) => SessionEvent | Refusal
}
