import type { Place } from '@office/core'
import type { Box } from './address.ts'
import type { Area, Formula, Reference } from './cell.ts'
import type { ColumnKey, RowKey, SheetId } from './ids.ts'

export interface CellAt { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }
export interface Reached { readonly on: SheetId; readonly area: Area; readonly shape: Reference['shape'] }
export type Home = Pick<CellAt, 'sheet'> & Partial<CellAt>
export interface KeptReach {
  readonly all: (formula: Formula, home: Home) => readonly Reached[]
  readonly added: (formula: Formula, home: Home) => readonly Reached[]
  readonly mentioned: (formula: Formula) => readonly Place[]
  readonly totalsOver: (on: SheetId, boxes: readonly Box[], way?: 'touch' | 'across') => readonly CellAt[]
  readonly changed: (cell: CellAt) => void
  readonly linesMoved: () => void
}
