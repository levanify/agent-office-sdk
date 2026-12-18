import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { ColumnIndex } from './column-index.ts'
import type { Block, Range, Value } from './value.ts'

export interface Desk {
  readonly sheet: number
  readonly row: number
  readonly column: number
  readonly date1904: boolean
  readonly today: number
  readonly now: number
  readonly random: () => number
  readonly read: (range: Range, down: number, right: number) => Scalar
  readonly visit: (range: Range, take: (value: Scalar, down: number, right: number) => boolean | undefined) => void
  readonly indexed: (column: Range) => ColumnIndex | undefined
  readonly extent: (range: Range) => { readonly rows: number; readonly columns: number }
  readonly range: (sheet: number, fromRow: number, fromColumn: number, toRow: number, toColumn: number) => Range | ErrorValue
  readonly one: (value: Value) => Scalar
  readonly block: (value: Value) => Block
  readonly onlyExcelKnows: () => never
  readonly rangeNamed: (address: string, style: 'A1' | 'R1C1') => Value
  readonly about: (range: Range, down: number, right: number) => CellFacts
  readonly sheetName: (sheet: number) => string
  readonly sheetCount: number
}
export interface CellFacts { readonly formula: string | undefined; readonly isTotal: boolean; readonly rowHidden: 'no' | 'by hand' | 'by a filter'; readonly format: string; readonly columnWidth: number; readonly locked: boolean }
