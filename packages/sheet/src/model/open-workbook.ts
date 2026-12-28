import type { BesideCells } from './beside-cells.ts'
import type { UserText, Gap, Place } from '@office/core'
import type { Margin, Source, WritesMargin } from '@office/draw'
import { areaIn, boxIn } from './boxes.ts'
import { find, anchorFor, addressOf, type Found } from './workbook-address.ts'
import { SeenHere } from './seen-here.ts'
import { seedValue } from './random-seed.ts'
import type { Run } from './axis.ts'
import type { Area, Cell, Result } from './cell.ts'
import { whyNoComment } from './comment-place.ts'
import { FreshCharts } from './fresh-charts.ts'
import { inheritedStyle } from './inherited-style.ts'
import type { KeptReach } from './kept-reach.ts'
import { KeptLayout, type SheetLayout } from './meaning.ts'
import type { ColumnKey, RowKey, SheetId } from './ids.ts'
import { PlaceIndex } from './place.ts'
import type { LineSize, SheetPartName, SheetParts } from './sheet-parts.ts'
import { sourceWithout } from './source-pieces.ts'
import type { CellStyle, StyleTable } from './style.ts'
import { isOnlyLonger } from './bare-sheets.ts'
import {
  Sheet,
  type Calculation,
  type Structure,
  type DefinedName,
  type Made,
  type OfferedResult,
  type OutsideBook,
  type Seen,
  type SheetReader,
  type Theme,
  type Touched,
  type WorkbookReader,
  type WorkbookStart,
} from './workbook.ts'

export type { Found } from './workbook-address.ts'
export class Workbook implements WorkbookReader, WritesMargin {
  readonly kind = 'sheet'
  readonly margin: Margin
  readonly theme: Theme
  readonly originalDoubt: string | undefined
  readonly #styles: StyleTable
  readonly #kept: Map<string, Uint8Array>
  readonly #unknown: readonly string[]
  #title: string
  #sheets: readonly Sheet[]
  #names: readonly DefinedName[]
  #structure: Structure | undefined
  #calculation: Calculation
  #outside: readonly OutsideBook[]
  #seen: SeenHere | undefined
  readonly #places = new PlaceIndex((id) => this.#sheets.find((s) => s.id === id))
  #cells: { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }[] = []
  #everything = true
  #movedBeside = new Set<BesideCells>()
  #offered: readonly OfferedResult[] = []
  #changedHere: boolean
  #calculator: object | undefined
  #closeCalculated: () => void = () => undefined
  readonly #layouts = new Map<SheetId, KeptLayout>()
  readonly freshCharts = new FreshCharts()
  #reach: KeptReach | undefined
  #spillFrom: Cell['spilledFrom']
  #asked: 'day' | 'random' | undefined
  constructor(start: WorkbookStart) {
    this.#title = start.title
    this.#sheets = start.sheets
    this.#styles = start.styles
    this.#names = start.names
    this.#structure = start.structure
    this.#calculation = start.calculation
    this.#kept = new Map(start.kept)
    this.#unknown = start.unknownParts
    this.#changedHere = start.changedHere
    this.margin = start.margin
    this.theme = start.theme
    this.#outside = start.outside
    this.originalDoubt = start.originalDoubt
  }
  get title(): string {
    return this.#title
  }
  get sheets(): readonly Sheet[] {
    return this.#sheets
  }
  get styles(): readonly CellStyle[] {
    return this.#styles.all
  }
  get names(): readonly DefinedName[] {
    return this.#names
  }
  get structure(): Structure | undefined {
    return this.#structure
  }
  get calculation(): Calculation {
    return this.#calculation
  }
  get outside(): readonly OutsideBook[] {
    return this.#outside
  }
  get seen(): Seen | undefined {
    return this.#seen
  }
  get unknownParts(): readonly string[] {
    return this.#unknown
  }
  get keptPaths(): readonly string[] {
    return [...this.#kept.keys()]
  }
  get changedHere(): boolean {
    return this.#changedHere
  }
  readonly closesWith = (close: () => void): void => {
    this.#closeCalculated = close
  }
  readonly close = (): void => {
    this.#closeCalculated()
    for (const sheet of this.#sheets) sheet.close()
    this.#sheets = []
    this.#kept.clear()
    this.#calculator = undefined
  }
  get calculator(): object | undefined {
    return this.#calculator
  }
  #timesEdited = 0
  get timesEdited(): number {
    return this.#timesEdited
  }
  get settled(): boolean {
    return this.#cells.length === 0 && !this.#everything && this.#movedBeside.size === 0 && this.#offered.length === 0
  }
  readonly askFresh = (what: 'day' | 'random'): void => {
    this.#asked = what
  }
  readonly takeAsked = (): 'day' | 'random' | undefined => {
    const asked = this.#asked
    this.#asked = undefined
    return asked
  }
  readonly calculateWith = (calculator: object): void => {
    this.#calculator = calculator
  }
  readonly style = (number: number): CellStyle => this.#styles.at(number)
  readonly keptPart = (path: string): Uint8Array | undefined => this.#kept.get(path)
  readonly sheet = (id: SheetId): Sheet | undefined => this.#sheets.find((s) => s.id === id)
  readonly sheetNamed = (name: string): Sheet | undefined => {
    const wanted = name.toLowerCase()
    return this.#sheets.find((s) => s.name.toLowerCase() === wanted)
  }

  readonly find = (address: string): Found | undefined => find(this, address)
  readonly areaOf = areaIn
  readonly boxOf = boxIn
  readonly anchorFor = (address: string): UserText | undefined => anchorFor(this, address)
  readonly whyNoComment = (anchor: UserText): string | undefined => whyNoComment(this, anchor)
  readonly sourceWithout = (source: Source, gone: UserText): readonly Source[] => sourceWithout(this, source, gone)
  readonly addressOf = (anchor: UserText): string | undefined => addressOf(this, anchor)
  readonly layoutOf = (sheet: SheetReader): SheetLayout => {
    const known = this.#layouts.get(sheet.id) ?? new KeptLayout(this, sheet)
    this.#layouts.set(sheet.id, known)
    return known.now(this, sheet)
  }
  readonly reachWith = (make: () => KeptReach): KeptReach => (this.#reach ??= make())
  readonly overlaps = (a: Place | Gap, b: Place): boolean => this.#places.overlaps(a, b)

  readonly rename = (title: string): string => {
    const before = this.#title
    this.#title = title
    this.#movedBeside.add('names')
    return before
  }
  readonly numberOfStyle = (style: CellStyle): number => this.#styles.numberFor(style)
  readonly putCell = (sheet: SheetId, row: RowKey, column: ColumnKey, next: Cell | undefined): Cell | undefined => {
    const here = this.#writesIn(sheet, row),
      before = here.putCell(row, column, next)
    this.#cells.push({ sheet, row, column })
    this.#timesEdited++
    if (before?.formula !== next?.formula) this.#reach?.changed({ sheet, row, column })
    if (before?.style !== next?.style) this.#movedBeside.add('looks')
    if (fillsBlock(before) || fillsBlock(next)) this.#everything = true
    this.#changedHere = true
    return before
  }
  readonly putResult = (
    sheet: SheetId,
    row: RowKey,
    column: ColumnKey,
    result: Result | undefined,
  ): Result | undefined => {
    const here = this.#writesIn(sheet, row),
      before = here.cell(row, column)
    here.putResult(row, column, result)
    return before?.result
  }
  readonly confirm = (sheet: SheetId, row: RowKey, column: ColumnKey): boolean =>
    this.#writesIn(sheet, row).confirm(row, column)
  readonly putSpill = (
    sheet: SheetId,
    row: RowKey,
    column: ColumnKey,
    from: Cell['spilledFrom'],
    result: Result | undefined,
  ): void => {
    const last = this.#spillFrom
    const spilledFrom = last?.row === from?.row && last?.column === from?.column ? last : from
    this.#spillFrom = spilledFrom
    const here = this.#writesIn(sheet, row),
      before = here.cell(row, column),
      inherited = inheritedStyle(here, row, column),
      bare = before === undefined || before.style === inherited
    here.putCell(
      row,
      column,
      from === undefined && result === undefined && bare
        ? undefined
        : { rich: undefined, formula: undefined, style: inherited, ...before, typed: null, result, spilledFrom },
    )
  }
  readonly putSpillArea = (sheet: SheetId, row: RowKey, column: ColumnKey, area: Area | undefined): void => {
    const here = this.#writesIn(sheet, row),
      before = here.cell(row, column)
    if (before?.formula?.kind === 'dynamic')
      here.putCell(row, column, { ...before, formula: { ...before.formula, area } })
  }
  readonly putPart = <Name extends SheetPartName>(
    sheet: SheetId,
    name: Name,
    next: SheetParts[Name],
  ): SheetParts[Name] => {
    if (name === 'tables') {
      this.#everything = true
      this.#reach?.linesMoved()
    }
    if (name === 'merges') this.#movedBeside.add('merges')
    if (name === 'standardWidth') this.#movedBeside.add('widths')
    this.#changedHere = true
    return this.#must(sheet).putPart(name, next)
  }
  readonly putRowSize = (sheet: SheetId, row: RowKey, next: LineSize | undefined): LineSize | undefined => {
    const before = this.#must(sheet).putRowSize(row, next)
    this.#changedHere = true
    if ((before?.hidden ?? false) !== (next?.hidden ?? false) || before?.filtered !== next?.filtered)
      this.#movedBeside.add('rows shown')
    if (before?.style !== next?.style) this.#inheritedLook()
    return before
  }
  readonly putColumnSize = (sheet: SheetId, column: ColumnKey, next: LineSize | undefined): LineSize | undefined => {
    const before = this.#must(sheet).putColumnSize(column, next)
    this.#changedHere = true
    this.#movedBeside.add('widths')
    if (before?.style !== next?.style) this.#inheritedLook()
    return before
  }
  #inheritedLook(): void {
    this.#movedBeside.add('looks')
    if (this.#calculation.precisionAsShown) this.#everything = true
  }
  readonly exchange = (id: SheetId, axis: 'rows' | 'columns', start: number, middle: number, end: number): void => {
    this.#lines(id)[axis].exchange(start, middle, end)
  }
  readonly insertRows = (id: SheetId, before: RowKey, runs: readonly Run<'RowKey'>[]): readonly Run<'RowKey'>[] =>
    this.#lines(id).rows.insert(before, runs)
  readonly insertColumns = (
    id: SheetId,
    before: ColumnKey,
    runs: readonly Run<'ColumnKey'>[],
  ): readonly Run<'ColumnKey'>[] => this.#lines(id).columns.insert(before, runs)
  readonly removeRows = (
    id: SheetId,
    runs: readonly Run<'RowKey'>[],
    fill: readonly Run<'RowKey'>[],
    forget: boolean,
  ): void => this.#lines(id).rows.remove(runs, fill, forget)
  readonly removeColumns = (
    id: SheetId,
    runs: readonly Run<'ColumnKey'>[],
    fill: readonly Run<'ColumnKey'>[],
    forget: boolean,
  ): void => this.#lines(id).columns.remove(runs, fill, forget)
  readonly putOutside = (next: readonly OutsideBook[]): readonly OutsideBook[] => {
    const before = this.#outside
    this.#outside = next
    this.moved()
    return before
  }
  checkpoint(): () => void {
    const changed = this.#changedHere,
      restoreStyles = this.#styles.checkpoint()
    return () => {
      restoreStyles()
      this.#changedHere = changed
    }
  }
  readonly beginBatch = (): void => {
    this.#seen = new SeenHere(
      this.#sheets.map(({ id, name }) => ({ id, name })),
      this.#sheets.flatMap((s) => s.parts.tables),
    )
  }
  readonly name = (made: Made): void => {
    this.#seen?.name(made)
  }
  readonly putSheets = (next: readonly Sheet[]): readonly Sheet[] => {
    const before = this.#sheets
    this.#sheets = next
    if (isOnlyLonger(before, next)) this.renamed()
    else this.moved()
    return before
  }
  readonly putNames = (next: readonly DefinedName[]): readonly DefinedName[] => {
    const before = this.#names
    this.#names = next
    this.renamed()
    return before
  }
  readonly putStructure = (next: Structure | null): Structure | null => {
    const before = this.#structure
    this.#structure = next ?? undefined
    this.moved()
    return before ?? null
  }
  readonly putCalculation = (next: Calculation): Calculation => {
    const before = this.#calculation
    this.#calculation = next.random === before.random ? next : { ...next, random: seedValue(next.random) }
    this.moved()
    return before
  }
  readonly putMoment = (moment: UserText | undefined): void => {
    const { moment: _before, ...rest } = this.#calculation
    this.#calculation = moment === undefined ? rest : { ...rest, moment }
  }
  readonly putKept = (path: string, next: Uint8Array | undefined): Uint8Array | undefined => {
    const before = this.#kept.get(path)
    if (next === undefined) this.#kept.delete(path)
    else this.#kept.set(path, next)
    return before
  }
  readonly renamed = (): void => {
    this.#reach = undefined
    this.#sheetsMoved()
  }
  #sheetsMoved(): void {
    this.#layouts.clear()
    this.freshCharts.forget()
    this.#movedBeside.add('names')
    this.#changedHere = true
    this.#places.clear()
  }
  readonly moved = (): void => {
    this.renamed()
    this.#everything = true
  }
  readonly offer = (results: readonly OfferedResult[]): void => {
    this.#offered = [...this.#offered, ...results]
  }
  get touched(): Touched {
    return { cells: this.#cells, everything: this.#everything, moved: this.#movedBeside, offered: this.#offered }
  }
  readonly takeTouched = (): Touched => {
    const { touched } = this
    this.#cells = []
    this.#everything = false
    this.#movedBeside = new Set()
    this.#offered = []
    return touched
  }
  #lines(id: SheetId): Sheet {
    const sheet = this.#must(id)
    this.#seen?.keep(sheet)
    this.#reach?.linesMoved()
    this.#sheetsMoved()
    this.#everything = true
    return sheet
  }
  #must(id: SheetId): Sheet {
    this.#layouts.delete(id)
    this.freshCharts.forget()
    return this.#there(id)
  }
  #writesIn(id: SheetId, row: RowKey): Sheet {
    this.#layouts.get(id)?.changed(row)
    this.freshCharts.forget()
    return this.#there(id)
  }
  #there(id: SheetId): Sheet {
    const sheet = this.sheet(id)
    if (sheet === undefined) throw new Error('That sheet is not in this workbook')
    return sheet
  }
}
const fillsBlock = (cell: Cell | undefined): boolean => {
  const area = cell?.formula?.kind === 'array' || cell?.formula?.kind === 'data_table' ? cell.formula.area : undefined
  return area !== undefined && (area.fromRow !== area.toRow || area.fromColumn !== area.toColumn)
}
