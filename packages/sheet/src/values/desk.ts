import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { LineIndex } from './line-index.ts'
import type { Block, Range, Value } from './value.ts'

export interface Desk {
  readonly sheet: number
  readonly row: number
  readonly column: number
  readonly plainFormula: boolean
  readonly calculationGeneration: 12 | 15 | undefined
  readonly legacyTextArguments: boolean
  readonly currencyRegion: () => 'US' | 'GB'
  readonly macRoman: boolean
  readonly date1904: boolean
  readonly today: number
  readonly now: number
  readonly random: () => number
  readonly read: (range: Range, down: number, right: number) => Scalar
  readonly visit: (range: Range, take: (value: Scalar, down: number, right: number) => boolean | undefined) => void
  readonly indexed: (line: Range) => LineIndex | undefined
  readonly extent: (range: Range) => { readonly rows: number; readonly columns: number }
  readonly range: (
    sheet: number,
    fromRow: number,
    fromColumn: number,
    toRow: number,
    toColumn: number,
  ) => Range | ErrorValue
  readonly one: (value: Value) => Scalar
  readonly block: (value: Value) => Block
  readonly testRecords: (
    criteria: Range,
    row: number,
    column: number,
    table: Block,
  ) => ((offset: number) => boolean) | undefined
  readonly onlyExcelKnows: () => never
  readonly spend: (work: number) => void
  readonly rangeNamed: (address: string, style: 'A1' | 'R1C1') => Value
  readonly pivotValue: (where: Range, measure: string, pairs: readonly (readonly [string, Scalar])[]) => Scalar
  readonly about: (range: Range, down: number, right: number) => CellFacts
  readonly sheetName: (sheet: number) => string
  readonly title: string
  readonly sheetCount: number
}
export interface CellFacts {
  readonly isFormula: boolean
  readonly formulaText: string | undefined
  readonly isTotal: boolean
  readonly rowHidden: 'no' | 'by hand' | 'by a filter'
  readonly format: string
  readonly columnWidth: number
  readonly locked: boolean
}
