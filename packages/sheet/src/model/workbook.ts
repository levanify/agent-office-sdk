import type { BesideCells } from './beside-cells.ts'
import { z } from 'zod'
import { Amount, KeptXml, UserText, listOf, record, type Gap, type Moment, type Place } from '@office/core'
import { Margin, type HasMargin, type MarginReader, type WritesMargin } from '@office/draw'
import { Axis, type AxisReader } from './axis.ts'
import { StoredFormula, type Cell, type Scalar } from './cell.ts'
import { SheetId, columnKey, mostColumns, mostRows, rowKey, type ColumnKey, type RowKey } from './ids.ts'
import type { FreshCharts } from './fresh-charts.ts'
import type { SheetLayout } from './meaning.ts'
import type { LineSize, SheetPartName, SheetParts } from './sheet-parts.ts'
import { FixedColour, type CellStyle, type StyleTable } from './style.ts'

export const visibilities = ['visible', 'hidden', 'veryHidden'] as const
export const DefinedName = record({ name: UserText, sheet: SheetId.optional(), means: StoredFormula, hidden: z.boolean(), note: UserText.optional() })
export type DefinedName = z.infer<typeof DefinedName>
export const Calculation = record({
  mode: z.enum(['auto', 'autoNoTable', 'manual']), loops: z.boolean(), loopCount: Amount, loopChange: Amount, precisionAsShown: z.boolean(), date1904: z.boolean(), zone: UserText, day: UserText.optional(), moment: UserText.optional(), random: Amount,
})
export type Calculation = z.infer<typeof Calculation>
export const OutsideBook = record({ number: Amount, name: UserText, part: UserText.optional() })
export type OutsideBook = z.infer<typeof OutsideBook>
export const themeColourNames = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const
export const Theme = record({ colours: listOf(FixedColour), major: UserText, minor: UserText, kept: KeptXml.optional() })
export type Theme = z.infer<typeof Theme>

export interface SheetReader {
  readonly id: SheetId
  readonly name: string
  readonly visibility: (typeof visibilities)[number]
  readonly rows: AxisReader<'RowKey'>
  readonly columns: AxisReader<'ColumnKey'>
  readonly rowSizes: ReadonlyMap<RowKey, LineSize>
  readonly columnSizes: ReadonlyMap<ColumnKey, LineSize>
  readonly parts: SheetParts
  readonly part: string | undefined
  readonly cell: (row: RowKey, column: ColumnKey) => Cell | undefined
  readonly cellsIn: (row: RowKey) => ReadonlyMap<ColumnKey, Cell> | undefined
  readonly filledRows: ReadonlyMap<RowKey, ReadonlyMap<ColumnKey, Cell>>
  readonly used: { readonly rows: number; readonly columns: number }
}
export interface Made { readonly as: string; readonly kind: 'rows' | 'columns' | 'sheet' | 'other'; readonly sheet: SheetId | undefined; readonly id: string; readonly row?: RowKey; readonly column?: ColumnKey }
export interface Seen {
  readonly sheets: readonly { readonly id: SheetId; readonly name: string }[]
  readonly rows: (sheet: SheetId) => AxisReader<'RowKey'> | undefined
  readonly columns: (sheet: SheetId) => AxisReader<'ColumnKey'> | undefined
  readonly made: readonly Made[]
}
export interface WorkbookReader extends HasMargin {
  readonly kind: 'sheet'
  readonly title: string
  readonly sheets: readonly SheetReader[]
  readonly sheet: (id: SheetId) => SheetReader | undefined
  readonly sheetNamed: (name: string) => SheetReader | undefined
  readonly styles: readonly CellStyle[]
  readonly style: (number: number) => CellStyle
  readonly names: readonly DefinedName[]
  readonly calculation: Calculation
  readonly outside: readonly OutsideBook[]
  readonly theme: Theme
  readonly unknownParts: readonly string[]
  readonly keptPart: (path: string) => Uint8Array | undefined
  readonly keptPaths: readonly string[]
  readonly changedHere: boolean
  readonly calculator: object | undefined
  readonly originalDoubt: string | undefined
  readonly seen: Seen | undefined
  readonly overlaps: (a: Place | Gap, b: Place) => boolean
  readonly layoutOf?: (sheet: SheetReader) => SheetLayout
  readonly freshCharts?: FreshCharts
}

export class Sheet implements SheetReader {
  readonly id: SheetId
  readonly rows: Axis<'RowKey'>
  readonly columns: Axis<'ColumnKey'>
  readonly rowSizes = new Map<RowKey, LineSize>()
  readonly columnSizes = new Map<ColumnKey, LineSize>()
  readonly part: string | undefined
  #name: string
  #visibility: (typeof visibilities)[number] = 'visible'
  readonly #cells = new Map<RowKey, Map<ColumnKey, Cell>>()
  #parts: SheetParts
  constructor(id: SheetId, name: string, parts: SheetParts, axes?: { readonly rows: Axis<'RowKey'>; readonly columns: Axis<'ColumnKey'> }, part?: string) {
    this.id = id
    this.#name = name
    this.#parts = parts
    this.part = part
    this.rows = axes?.rows ?? new Axis(rowKey, [{ first: rowKey(1), count: rowKey(mostRows) }])
    this.columns = axes?.columns ?? new Axis(columnKey, [{ first: columnKey(1), count: columnKey(mostColumns) }])
  }
  get name(): string { return this.#name }
  get visibility(): (typeof visibilities)[number] { return this.#visibility }
  get parts(): SheetParts { return this.#parts }
  readonly rename = (next: string): string => { const before = this.#name; this.#name = next; return before }
  readonly show = (next: (typeof visibilities)[number]): (typeof visibilities)[number] => { const before = this.#visibility; this.#visibility = next; return before }
  get filledRows(): ReadonlyMap<RowKey, ReadonlyMap<ColumnKey, Cell>> { return this.#cells }
  readonly cell = (row: RowKey, column: ColumnKey): Cell | undefined => this.#cells.get(row)?.get(column)
  readonly cellsIn = (row: RowKey): ReadonlyMap<ColumnKey, Cell> | undefined => this.#cells.get(row)
  get used(): { readonly rows: number; readonly columns: number } {
    let rows = 0, columns = 0
    for (const [row, cells] of this.#cells) {
      rows = Math.max(rows, this.rows.positionOf(row) ?? 0)
      for (const column of cells.keys()) columns = Math.max(columns, this.columns.positionOf(column) ?? 0)
    }
    return { rows, columns }
  }
  readonly putCell = (row: RowKey, column: ColumnKey, next: Cell | undefined): Cell | undefined => {
    const cells = this.#cells.get(row), before = cells?.get(column)
    if (next !== undefined) { if (cells === undefined) this.#cells.set(row, new Map([[column, next]])); else cells.set(column, next) }
    else if (cells !== undefined) { cells.delete(column); if (cells.size === 0) this.#cells.delete(row) }
    return before
  }
  readonly putPart = <Name extends SheetPartName>(name: Name, next: SheetParts[Name]): SheetParts[Name] => {
    const before = this.#parts[name]
    this.#parts = { ...this.#parts, [name]: next }
    return before
  }
  readonly putRowSize = (row: RowKey, next: LineSize | undefined): LineSize | undefined => {
    const before = this.rowSizes.get(row)
    if (next === undefined) this.rowSizes.delete(row); else this.rowSizes.set(row, next)
    return before
  }
  readonly putColumnSize = (column: ColumnKey, next: LineSize | undefined): LineSize | undefined => {
    const before = this.columnSizes.get(column)
    if (next === undefined) this.columnSizes.delete(column); else this.columnSizes.set(column, next)
    return before
  }
}

export interface OfferedResult { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey; readonly value: Scalar | undefined; readonly reads: string | undefined }
export interface Touched { readonly cells: readonly { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }[]; readonly everything: boolean; readonly moved: ReadonlySet<BesideCells>; readonly offered: readonly OfferedResult[] }
export interface WorkbookStart {
  readonly title: string
  readonly sheets: readonly Sheet[]
  readonly styles: StyleTable
  readonly names: readonly DefinedName[]
  readonly calculation: Calculation
  readonly outside: readonly OutsideBook[]
  readonly theme: Theme
  readonly unknownParts: readonly string[]
  readonly kept: ReadonlyMap<string, Uint8Array>
  readonly margin: Margin
  readonly changedHere: boolean
  readonly originalDoubt: string | undefined
}
export type { Moment, MarginReader, WritesMargin }
