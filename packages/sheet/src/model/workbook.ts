import type { ColumnsTouched, RowsTouched, SheetMoment } from './touched-cells.ts'
import type { Box } from './address.ts'
import { RecentPivots } from './recent-pivots.ts'
import { FormulaShapes, type FormulaShape } from './formula-shape.ts'
import { RowCells } from './row-cells.ts'
import { RuleAreas } from './rule-areas.ts'
import type { BesideCells } from './beside-cells.ts'
import { Schema } from 'effect'
import { Amount, KeptXml, UserText, listOf, record, type Gap, type Moment, type Place } from '@office/core'
import { Margin, type HasMargin, type MarginReader, type WritesMargin } from '@office/draw'
import { Axis, type AxisReader } from './axis.ts'
import { StoredFormula, type Cell, type Result, type Scalar } from './cell.ts'
import { SheetId, type TableId, columnKey, mostColumns, mostRows, rowKey, type ColumnKey, type RowKey } from './ids.ts'
import type { BlockFormula, FixedBlock } from './fixed-blocks.ts'
import type { FreshCharts } from './fresh-charts.ts'
import type { KeptReach } from './kept-reach.ts'
import type { SheetLayout } from './meaning.ts'
import type { LineSize, SheetPartName, SheetParts } from './sheet-parts.ts'
import { FixedColour, type CellStyle, type StyleTable } from './style.ts'

export const tabActions = ['add', 'copy', 'delete', 'move', 'rename', 'visibility'] as const
export const Structure = record({
  allowed: listOf(Schema.Literals(tabActions)),
  managed: Schema.optional(Schema.Literal(true)),
})
export type Structure = typeof Structure.Type
export const visibilities = ['visible', 'hidden', 'veryHidden'] as const
export const DefinedName = record({
  name: UserText,
  sheet: Schema.optional(SheetId),
  means: StoredFormula,
  hidden: Schema.Boolean,
  note: Schema.optional(UserText),
})
export type DefinedName = typeof DefinedName.Type
export const currencyRegion = Schema.Literals(['US', 'GB'])
export const characterSet = Schema.Literals(['windows-1252', 'mac-roman'])
export function legacyGeneration(id: number | undefined): 12 | 15 | undefined {
  if (id === undefined) return undefined
  const generation = Math.floor(id / 10_000)
  return generation === 12 || generation === 15 ? generation : undefined
}
export const Calculation = record({
  currencyRegion: Schema.optional(currencyRegion),
  characterSet: Schema.optional(characterSet),
  legacyCalcId: Schema.optional(Amount),
  mode: Schema.Literals(['auto', 'autoNoTable', 'manual']),
  loops: Schema.Boolean,
  loopCount: Amount,
  loopChange: Amount,
  precisionAsShown: Schema.Boolean,
  date1904: Schema.Boolean,
  zone: UserText,
  day: Schema.optional(UserText),
  moment: Schema.optional(UserText),
  random: Amount,
})
export type Calculation = typeof Calculation.Type
export const OutsideBook = record({ number: Amount, name: UserText, part: Schema.optional(UserText) })
export type OutsideBook = typeof OutsideBook.Type
export const themeColourNames = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const
export const Theme = record({
  colours: listOf(FixedColour),
  major: UserText,
  minor: UserText,
  kept: Schema.optional(KeptXml),
})
export type Theme = typeof Theme.Type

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
  readonly formulaShape?: (row: RowKey, column: ColumnKey) => FormulaShape | undefined
  readonly cellsIn: (row: RowKey) => ReadonlyMap<ColumnKey, Cell> | undefined
  readonly filledRows: ReadonlyMap<RowKey, ReadonlyMap<ColumnKey, Cell>>
  readonly used: { readonly rows: number; readonly columns: number }
  readonly maySpillTo?: (row?: RowKey, column?: ColumnKey) => boolean
  readonly hasFixedBlocks?: () => boolean
  readonly fixedBlocks?: () => readonly FixedBlock[]
  readonly blockFormulas?: () => readonly BlockFormula[]
  readonly rowsTouched?: (since: number | undefined) => RowsTouched
  readonly recentPivots?: RecentPivots
  readonly areasWithRules?: (near: readonly Box[]) => readonly Box[]
  readonly columnsTouched?: (since: SheetMoment | undefined) => ColumnsTouched
}
export interface Made {
  readonly as: string
  readonly kind: 'rows' | 'columns' | 'sheet' | 'other'
  readonly sheet: SheetId | undefined
  readonly id: string
  readonly row?: RowKey
  readonly column?: ColumnKey
}
export interface Seen {
  readonly sheets: readonly { readonly id: SheetId; readonly name: string }[]
  readonly tables: readonly {
    readonly id: TableId
    readonly name: string
    readonly columns: readonly { readonly column: ColumnKey; readonly name: string }[]
  }[]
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
  readonly structure?: Structure | undefined
  readonly calculation: Calculation
  readonly outside: readonly OutsideBook[]
  readonly theme: Theme
  readonly unknownParts: readonly string[]
  readonly keptPart: (path: string) => Uint8Array | undefined
  readonly keptPaths: readonly string[]
  readonly changedHere: boolean
  readonly timesEdited?: number
  readonly calculator: object | undefined
  readonly originalDoubt: string | undefined
  readonly seen: Seen | undefined
  readonly sheetsBefore?: Seen['sheets'] | undefined
  readonly overlaps: (a: Place | Gap, b: Place) => boolean
  readonly layoutOf?: (sheet: SheetReader) => SheetLayout
  readonly freshCharts?: FreshCharts
  readonly reachWith?: (make: () => KeptReach) => KeptReach
}

interface Used {
  readonly rows: number
  readonly columns: number
}
const isFixed = (cell: Cell | undefined): boolean =>
  cell?.formula?.kind === 'array' || cell?.formula?.kind === 'data_table'
export class Sheet implements SheetReader {
  readonly id: SheetId
  readonly rows: Axis<'RowKey'>
  readonly columns: Axis<'ColumnKey'>
  readonly rowSizes = new Map<RowKey, LineSize>()
  readonly columnSizes = new Map<ColumnKey, LineSize>()
  readonly part: string | undefined
  #name: string
  #visibility: (typeof visibilities)[number] = 'visible'
  readonly #cells = new Map<RowKey, RowCells>()
  readonly #borrowed = new Set<RowKey>()
  readonly #shapes = new FormulaShapes()
  readonly #spilling = new Map<string, { readonly row: RowKey; readonly column: ColumnKey }>()
  #fixed = 0
  #turn = 0
  #touched: Map<RowKey, number> | undefined
  readonly #touchedColumns = new Map<ColumnKey, number>()
  #sized = 0
  #used: Used | undefined
  #axes = ''
  #parts: SheetParts
  constructor(
    id: SheetId,
    name: string,
    parts: SheetParts,
    axes?: { readonly rows: Axis<'RowKey'>; readonly columns: Axis<'ColumnKey'> },
    part?: string,
  ) {
    this.id = id
    this.#name = name
    this.#parts = parts
    this.part = part
    this.rows = axes?.rows ?? new Axis(rowKey, [{ first: rowKey(1), count: rowKey(mostRows) }])
    this.columns = axes?.columns ?? new Axis(columnKey, [{ first: columnKey(1), count: columnKey(mostColumns) }])
  }
  close(): void {
    this.#cells.clear()
  }
  get name(): string {
    return this.#name
  }
  get visibility(): (typeof visibilities)[number] {
    return this.#visibility
  }
  get parts(): SheetParts {
    return this.#parts
  }
  readonly rename = (next: string): string => {
    const before = this.#name
    this.#name = next
    return before
  }
  readonly show = (next: (typeof visibilities)[number]): (typeof visibilities)[number] => {
    const before = this.#visibility
    this.#visibility = next
    return before
  }
  get filledRows(): ReadonlyMap<RowKey, ReadonlyMap<ColumnKey, Cell>> {
    return this.#cells
  }
  readonly cell = (row: RowKey, column: ColumnKey): Cell | undefined => this.#cells.get(row)?.get(column)
  readonly cellsIn = (row: RowKey): ReadonlyMap<ColumnKey, Cell> | undefined => this.#cells.get(row)
  readonly hasFixedBlocks = (): boolean => this.#fixed > 0
  readonly maySpillTo = (row?: RowKey, column?: ColumnKey): boolean => {
    if (row === undefined || column === undefined || this.#spilling.size === 0) return this.#spilling.size > 0
    const down = this.rows.positionOf(row) ?? 0,
      right = this.columns.positionOf(column) ?? 0
    return [...this.#spilling.values()].some(
      (s) =>
        (this.rows.positionOf(s.row) ?? Infinity) <= down && (this.columns.positionOf(s.column) ?? Infinity) <= right,
    )
  }
  readonly rowsTouched = (since: number | undefined): RowsTouched => {
    const touched = (this.#touched ??= new Map<RowKey, number>()),
      turn = this.#turn
    return {
      turn,
      sizes: since === undefined || this.#sized > since,
      rows:
        since === undefined
          ? undefined
          : since === turn
            ? []
            : [...touched].flatMap(([row, at]) => (at > since ? [row] : [])),
    }
  }
  readonly recentPivots = new RecentPivots()
  readonly #ruleAreas = new RuleAreas()
  readonly areasWithRules = (near: readonly Box[]): readonly Box[] =>
    this.#ruleAreas.crossing(this, this.#axesNow, near)
  readonly columnsTouched = (since: SheetMoment | undefined): ColumnsTouched => {
    this.#touched ??= new Map<RowKey, number>()
    const now = { turn: this.#turn, axes: this.#axesNow }
    return {
      now,
      columns:
        since?.axes === now.axes
          ? [...this.#touchedColumns].flatMap(([column, at]) => (at > since.turn ? [column] : []))
          : undefined,
    }
  }
  #touch(row: RowKey, column?: ColumnKey): void {
    if (this.#touched === undefined) return
    this.#touched.set(row, ++this.#turn)
    if (column !== undefined) this.#touchedColumns.set(column, this.#turn)
  }
  get #axesNow(): string {
    return `${this.rows.changes} ${this.columns.changes}`
  }
  get used(): { readonly rows: number; readonly columns: number } {
    const axes = this.#axesNow
    if (this.#used !== undefined && this.#axes === axes) return this.#used
    let rows = 0,
      columns = 0
    for (const [row, cells] of this.#cells) {
      rows = Math.max(rows, this.rows.positionOf(row) ?? 0)
      for (const column of cells.keys()) columns = Math.max(columns, this.columns.positionOf(column) ?? 0)
    }
    this.#axes = axes
    return (this.#used = { rows, columns })
  }
  #reaches(row: RowKey, column: ColumnKey, more: boolean): void {
    const used = this.#used
    if (used === undefined || this.#axes !== this.#axesNow) return
    const at = this.rows.positionOf(row) ?? 0,
      across = this.columns.positionOf(column) ?? 0
    if (more) this.#used = { ...used, rows: Math.max(used.rows, at), columns: Math.max(used.columns, across) }
    else if (at >= used.rows || across >= used.columns) this.#used = undefined
  }
  borrowRow(row: RowKey, lender: Sheet): void {
    const cells = lender.#cells.get(row)
    if (cells === undefined) return
    if (lender.#fixed > 0) this.#fixed++
    this.#cells.set(row, cells)
    this.#borrowed.add(row)
  }
  #ownRow(row: RowKey): RowCells | undefined {
    const cells = this.#cells.get(row)
    if (cells === undefined || this.#borrowed.size === 0 || !this.#borrowed.delete(row)) return cells
    const own = new RowCells(row, this.#shapes, cells)
    this.#cells.set(row, own)
    return own
  }
  readonly putCell = (
    row: RowKey,
    column: ColumnKey,
    next: Cell | undefined,
    shape?: FormulaShape,
  ): Cell | undefined => {
    const cells = this.#ownRow(row),
      before = cells?.get(column)
    this.#touch(row, column)
    this.#fixed += Number(isFixed(next)) - Number(isFixed(before))
    if (next?.formula?.kind === 'dynamic') this.#spilling.set(`${row} ${column}`, { row, column })
    else if (before?.formula?.kind === 'dynamic') this.#spilling.delete(`${row} ${column}`)
    if ((before === undefined) !== (next === undefined)) this.#reaches(row, column, next !== undefined)
    if (next !== undefined) {
      const here = cells ?? new RowCells(row, this.#shapes)
      here.put(column, next, shape)
      if (cells === undefined) this.#cells.set(row, here)
    } else if (cells !== undefined) {
      cells.delete(column)
      if (cells.size === 0) this.#cells.delete(row)
    }
    return before
  }
  readonly putResult = (row: RowKey, column: ColumnKey, result: Result | undefined): void => {
    if (this.#ownRow(row)?.putResult(column, result) === true) {
      this.#touch(row, column)
      return
    }
    const before = this.cell(row, column)
    if (before !== undefined)
      this.putCell(row, column, {
        ...before,
        result: before.formula === undefined && before.spilledFrom === undefined ? undefined : result,
      })
  }
  readonly confirm = (row: RowKey, column: ColumnKey): boolean => {
    this.#touch(row, column)
    return this.#ownRow(row)?.confirm(column) === true
  }
  readonly formulaShape = (row: RowKey, column: ColumnKey): FormulaShape | undefined =>
    this.#cells.get(row)?.shapeAt(column)
  readonly putPart = <Name extends SheetPartName>(name: Name, next: SheetParts[Name]): SheetParts[Name] => {
    const before = this.#parts[name]
    this.#parts = { ...this.#parts, [name]: next }
    return before
  }
  readonly putRowSize = (row: RowKey, next: LineSize | undefined): LineSize | undefined => {
    const before = this.rowSizes.get(row)
    this.#touch(row)
    this.#sized = this.#turn
    if (next === undefined) this.rowSizes.delete(row)
    else this.rowSizes.set(row, next)
    return before
  }
  readonly putColumnSize = (column: ColumnKey, next: LineSize | undefined): LineSize | undefined => {
    const before = this.columnSizes.get(column)
    if (next === undefined) this.columnSizes.delete(column)
    else this.columnSizes.set(column, next)
    return before
  }
}

export interface OfferedResult {
  readonly sheet: SheetId
  readonly row: RowKey
  readonly column: ColumnKey
  readonly value: Scalar | undefined
  readonly reads: string | undefined
}
export interface Touched {
  readonly cells: readonly { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }[]
  readonly everything: boolean
  readonly moved: ReadonlySet<BesideCells>
  readonly offered: readonly OfferedResult[]
}
export interface WorkbookStart {
  readonly title: string
  readonly sheets: readonly Sheet[]
  readonly styles: StyleTable
  readonly names: readonly DefinedName[]
  readonly structure?: Structure | undefined
  readonly calculation: Calculation
  readonly outside: readonly OutsideBook[]
  readonly theme: Theme
  readonly unknownParts: readonly string[]
  readonly kept: ReadonlyMap<string, Uint8Array>
  readonly margin: Margin
  readonly changedHere: boolean
  readonly originalDoubt: string | undefined
}
export type { ColumnsTouched, Moment, MarginReader, RowsTouched, SheetMoment, WritesMargin }
