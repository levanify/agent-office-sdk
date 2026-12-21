import type { BesideCells } from './beside-cells.ts'
import { UserText, type Gap, type Place } from '@office/core'
import type { Margin, Source, WritesMargin } from '@office/draw'
import { readSpot, writeBox, quotedSheet, type Box, type Spot } from './address.ts'
import { Axis, type Run } from './axis.ts'
import type { Area, Cell, Result } from './cell.ts'
import { whyNoComment } from './comment-place.ts'
import { addressOfDrawing } from './drawing-place.ts'
import { FreshCharts } from './fresh-charts.ts'
import { inheritedStyle } from './inherited-style.ts'
import type { KeptReach } from './kept-reach.ts'
import { KeptLayout, type SheetLayout } from './meaning.ts'
import { columnKey, rowKey, type ColumnKey, type RowKey, type SheetId } from './ids.ts'
import { PlaceIndex, areaName, readAreaName } from './place.ts'
import type { LineSize, SheetPartName, SheetParts } from './sheet-parts.ts'
import { sourceWithout } from './source-pieces.ts'
import type { CellStyle, StyleTable } from './style.ts'
import { Sheet, type Calculation, type Structure, type DefinedName, type Made, type OfferedResult, type OutsideBook, type Seen, type SheetReader, type Theme, type Touched, type WorkbookReader, type WorkbookStart } from './workbook.ts'

export interface Found { readonly sheet: SheetReader; readonly box: Box; readonly area: Area; readonly whole: Spot['whole'] }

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
  readonly #layouts = new Map<SheetId, KeptLayout>()
  readonly freshCharts = new FreshCharts()
  #reach: KeptReach | undefined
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
  get title(): string { return this.#title }
  get sheets(): readonly Sheet[] { return this.#sheets }
  get styles(): readonly CellStyle[] { return this.#styles.all }
  get names(): readonly DefinedName[] { return this.#names }
  get structure(): Structure | undefined { return this.#structure }
  get calculation(): Calculation { return this.#calculation }
  get outside(): readonly OutsideBook[] { return this.#outside }
  get seen(): Seen | undefined { return this.#seen }
  get unknownParts(): readonly string[] { return this.#unknown }
  get keptPaths(): readonly string[] { return [...this.#kept.keys()] }
  get changedHere(): boolean { return this.#changedHere }
  get calculator(): object | undefined { return this.#calculator }
  get settled(): boolean { return this.#cells.length === 0 && !this.#everything && this.#movedBeside.size === 0 && this.#offered.length === 0 }
  readonly askFresh = (what: 'day' | 'random'): void => { this.#asked = what }
  readonly takeAsked = (): 'day' | 'random' | undefined => { const asked = this.#asked; this.#asked = undefined; return asked }
  readonly calculateWith = (calculator: object): void => { this.#calculator = calculator }
  readonly style = (number: number): CellStyle => this.#styles.at(number)
  readonly keptPart = (path: string): Uint8Array | undefined => this.#kept.get(path)
  readonly sheet = (id: SheetId): Sheet | undefined => this.#sheets.find((s) => s.id === id)
  readonly sheetNamed = (name: string): Sheet | undefined => { const wanted = name.toLowerCase(); return this.#sheets.find((s) => s.name.toLowerCase() === wanted) }

  readonly find = (address: string): Found | undefined => {
    const spot = readSpot(address), sheet = spot?.sheet === undefined ? this.#sheets[0] : this.sheetNamed(spot.sheet)
    if (spot === undefined || sheet === undefined) return undefined
    const box = spot.box ?? { fromRow: 1, fromColumn: 1, toRow: Math.max(1, sheet.used.rows), toColumn: Math.max(1, sheet.used.columns) }
    const area = this.areaOf(sheet, box)
    return area === undefined ? undefined : { sheet, box, area, whole: spot.whole }
  }
  readonly areaOf = (sheet: SheetReader, box: Box): Area | undefined => {
    const fromRow = sheet.rows.keyAt(box.fromRow), toRow = sheet.rows.keyAt(box.toRow), fromColumn = sheet.columns.keyAt(box.fromColumn), toColumn = sheet.columns.keyAt(box.toColumn)
    return fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined ? undefined : { fromRow, fromColumn, toRow, toColumn }
  }
  readonly boxOf = (sheet: SheetReader, area: Area): Box | undefined => {
    const fromRow = sheet.rows.positionOf(area.fromRow), toRow = sheet.rows.positionOf(area.toRow), fromColumn = sheet.columns.positionOf(area.fromColumn), toColumn = sheet.columns.positionOf(area.toColumn)
    return fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined ? undefined : { fromRow, fromColumn, toRow, toColumn }
  }
  readonly anchorFor = (address: string): UserText | undefined => {
    const seen = this.#seen, { text, rows: madeRow, columns: madeColumn } = withoutMadeNames(address, seen, (sheet) => this.sheet(sheet)?.name), spot = readSpot(text), name = spot?.sheet?.toLowerCase()
    const before = seen?.sheets.find((s) => s.name.toLowerCase() === name), sheet = name === undefined ? this.#sheets[0] : this.sheetNamed(name) ?? (before === undefined ? undefined : this.sheet(before.id))
    if (sheet === undefined || spot === undefined) return undefined
    const rows = seen?.rows(sheet.id) ?? sheet.rows, columns = seen?.columns(sheet.id) ?? sheet.columns, { used } = sheet, box = spot.box ?? { fromRow: 1, fromColumn: 1, toRow: Math.max(1, used.rows), toColumn: Math.max(1, used.columns) }
    const fromRow = madeRow ?? rows.keyAt(box.fromRow), toRow = madeRow ?? rows.keyAt(box.toRow), fromColumn = madeColumn ?? columns.keyAt(box.fromColumn), toColumn = madeColumn ?? columns.keyAt(box.toColumn)
    if (fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined || this.boxOf(sheet, { fromRow, toRow, fromColumn, toColumn }) === undefined) return undefined
    return UserText.parse(areaName(sheet.id, { fromRow, toRow, fromColumn, toColumn }, spot.whole))
  }
  readonly whyNoComment = (anchor: UserText): string | undefined => whyNoComment(this, anchor)
  readonly sourceWithout = (source: Source, gone: UserText): readonly Source[] => sourceWithout(this, source, gone)
  readonly addressOf = (anchor: UserText): string | undefined => {
    const named = readAreaName(anchor), sheet = this.#sheets.find((s) => s.id === named?.sheet)
    if (named === undefined) return addressOfDrawing(this, anchor)
    if (sheet === undefined) return undefined
    if (named.whole === 'sheet') return quotedSheet(sheet.name)
    const firstRow = sheet.rows.keyAt(1), lastRow = sheet.rows.keyAt(sheet.rows.length), firstColumn = sheet.columns.keyAt(1), lastColumn = sheet.columns.keyAt(sheet.columns.length)
    if (firstRow === undefined || lastRow === undefined || firstColumn === undefined || lastColumn === undefined) return undefined
    const { from: fromRow, to: toRow } = named.rows ?? { from: firstRow, to: lastRow }, { from: fromColumn, to: toColumn } = named.columns ?? { from: firstColumn, to: lastColumn }
    const box = this.boxOf(sheet, { fromRow, fromColumn, toRow, toColumn })
    return box === undefined ? undefined : `${quotedSheet(sheet.name)}!${writeBox(box, named.whole)}`
  }
  readonly layoutOf = (sheet: SheetReader): SheetLayout => { const known = this.#layouts.get(sheet.id) ?? new KeptLayout(this, sheet); this.#layouts.set(sheet.id, known); return known.now(this, sheet) }
  readonly reachWith = (make: () => KeptReach): KeptReach => this.#reach ??= make()
  readonly overlaps = (a: Place | Gap, b: Place): boolean => this.#places.overlaps(a, b)

  readonly rename = (title: string): string => { const before = this.#title; this.#title = title; this.#movedBeside.add('names'); return before }
  readonly numberOfStyle = (style: CellStyle): number => this.#styles.numberFor(style)
  readonly putCell = (sheet: SheetId, row: RowKey, column: ColumnKey, next: Cell | undefined): Cell | undefined => {
    const here = this.#writesIn(sheet, row), before = here.putCell(row, column, next)
    this.#cells.push({ sheet, row, column })
    if (before?.formula !== next?.formula) this.#reach?.changed({ sheet, row, column })
    if (before?.style !== next?.style) this.#movedBeside.add('looks')
    if (fillsBlock(before) || fillsBlock(next)) this.#everything = true
    this.#changedHere = true
    return before
  }
  readonly putResult = (sheet: SheetId, row: RowKey, column: ColumnKey, result: Result | undefined): Result | undefined => {
    const here = this.#writesIn(sheet, row), before = here.cell(row, column)
    if (before !== undefined) here.putCell(row, column, { ...before, result: before.formula === undefined && before.spilledFrom === undefined ? undefined : result })
    return before?.result
  }
  readonly putSpill = (sheet: SheetId, row: RowKey, column: ColumnKey, from: Cell['spilledFrom'], result: Result | undefined): void => {
    const here = this.#writesIn(sheet, row), before = here.cell(row, column), inherited = inheritedStyle(here, row, column), bare = before === undefined || before.style === inherited
    here.putCell(row, column, from === undefined && result === undefined && bare ? undefined : { rich: undefined, formula: undefined, style: inherited, ...before, typed: null, result, spilledFrom: from })
  }
  readonly putSpillArea = (sheet: SheetId, row: RowKey, column: ColumnKey, area: Area | undefined): void => {
    const here = this.#writesIn(sheet, row), before = here.cell(row, column)
    if (before?.formula?.kind === 'dynamic') here.putCell(row, column, { ...before, formula: { ...before.formula, area } })
  }
  readonly putPart = <Name extends SheetPartName>(sheet: SheetId, name: Name, next: SheetParts[Name]): SheetParts[Name] => {
    if (name === 'tables') { this.#everything = true; this.#reach?.linesMoved() }
    if (name === 'merges') this.#movedBeside.add('merges')
    if (name === 'standardWidth') this.#movedBeside.add('widths')
    this.#changedHere = true
    return this.#must(sheet).putPart(name, next)
  }
  readonly putRowSize = (sheet: SheetId, row: RowKey, next: LineSize | undefined): LineSize | undefined => {
    const before = this.#must(sheet).putRowSize(row, next)
    this.#changedHere = true
    if ((before?.hidden ?? false) !== (next?.hidden ?? false) || before?.filtered !== next?.filtered) this.#movedBeside.add('rows shown')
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
  #inheritedLook(): void { this.#movedBeside.add('looks'); if (this.#calculation.precisionAsShown) this.#everything = true }
  readonly exchange = (id: SheetId, axis: 'rows' | 'columns', start: number, middle: number, end: number): void => {
    this.#lines(id)[axis].exchange(start, middle, end)
  }
  readonly insertRows = (id: SheetId, before: RowKey, runs: readonly Run<'RowKey'>[]): readonly Run<'RowKey'>[] => this.#lines(id).rows.insert(before, runs)
  readonly insertColumns = (id: SheetId, before: ColumnKey, runs: readonly Run<'ColumnKey'>[]): readonly Run<'ColumnKey'>[] => this.#lines(id).columns.insert(before, runs)
  readonly removeRows = (id: SheetId, runs: readonly Run<'RowKey'>[], fill: readonly Run<'RowKey'>[], forget: boolean): void => this.#lines(id).rows.remove(runs, fill, forget)
  readonly removeColumns = (id: SheetId, runs: readonly Run<'ColumnKey'>[], fill: readonly Run<'ColumnKey'>[], forget: boolean): void => this.#lines(id).columns.remove(runs, fill, forget)
  readonly putOutside = (next: readonly OutsideBook[]): readonly OutsideBook[] => { const before = this.#outside; this.#outside = next; this.moved(); return before }
  checkpoint(): () => void {
    const changed = this.#changedHere, restoreStyles = this.#styles.checkpoint()
    return () => {
      restoreStyles()
      this.#changedHere = changed
    }
  }
  readonly beginBatch = (): void => { this.#seen = new SeenHere(this.#sheets.map(({ id, name }) => ({ id, name })), this.#sheets.flatMap((s) => s.parts.tables)) }
  readonly name = (made: Made): void => { this.#seen?.name(made) }
  readonly putSheets = (next: readonly Sheet[]): readonly Sheet[] => { const before = this.#sheets; this.#sheets = next; this.moved(); return before }
  readonly putNames = (next: readonly DefinedName[]): readonly DefinedName[] => { const before = this.#names; this.#names = next; this.renamed(); return before }
  readonly putStructure = (next: Structure | null): Structure | null => { const before = this.#structure; this.#structure = next ?? undefined; this.moved(); return before ?? null }
  readonly putCalculation = (next: Calculation): Calculation => { const before = this.#calculation; this.#calculation = next; this.moved(); return before }
  readonly putMoment = (moment: UserText | undefined): void => { const { moment: _before, ...rest } = this.#calculation; this.#calculation = moment === undefined ? rest : { ...rest, moment } }
  readonly putKept = (path: string, next: Uint8Array | undefined): Uint8Array | undefined => {
    const before = this.#kept.get(path)
    if (next === undefined) this.#kept.delete(path); else this.#kept.set(path, next)
    return before
  }
  readonly renamed = (): void => { this.#reach = undefined; this.#sheetsMoved() }
  #sheetsMoved(): void { this.#layouts.clear(); this.freshCharts.forget(); this.#movedBeside.add('names'); this.#changedHere = true; this.#places.clear() }
  readonly moved = (): void => { this.renamed(); this.#everything = true }
  readonly offer = (results: readonly OfferedResult[]): void => { this.#offered = [...this.#offered, ...results] }
  get touched(): Touched { return { cells: this.#cells, everything: this.#everything, moved: this.#movedBeside, offered: this.#offered } }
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
const fillsBlock = (cell: Cell | undefined): boolean => { const area = cell?.formula?.kind === 'array' || cell?.formula?.kind === 'data_table' ? cell.formula.area : undefined; return area !== undefined && (area.fromRow !== area.toRow || area.fromColumn !== area.toColumn) }
function withoutMadeNames(address: string, seen: Seen | undefined, nameOf: (sheet: SheetId) => string | undefined): { readonly text: string; readonly rows: RowKey | undefined; readonly columns: ColumnKey | undefined } {
  let rows: RowKey | undefined, columns: ColumnKey | undefined
  const text = address.replace(/\{([A-Za-z_][\w.-]*)\}/g, (all, name: string) => {
    const made = seen?.made.find((m) => m.as === name)
    if (made?.row !== undefined) { rows = made.row; return '1' }
    if (made?.column !== undefined) { columns = made.column; return 'A' }
    return made?.kind !== 'sheet' || made.sheet === undefined ? all : quotedSheet(nameOf(made.sheet) ?? made.id)
  })
  return { text, rows, columns }
}
class SeenHere implements Seen {
  readonly sheets: Seen['sheets']
  readonly tables: Seen['tables']
  readonly #rows = new Map<SheetId, Axis<'RowKey'>>()
  readonly #columns = new Map<SheetId, Axis<'ColumnKey'>>()
  #made: readonly Made[] = []
  constructor(sheets: Seen['sheets'], tables: Seen['tables']) { this.sheets = sheets; this.tables = tables }
  get made(): readonly Made[] { return this.#made }
  readonly rows = (sheet: SheetId): Axis<'RowKey'> | undefined => this.#rows.get(sheet)
  readonly columns = (sheet: SheetId): Axis<'ColumnKey'> | undefined => this.#columns.get(sheet)
  readonly name = (made: Made): void => { this.#made = [...this.#made, made] }
  readonly keep = (sheet: Sheet): void => {
    if (this.#rows.has(sheet.id)) return
    this.#rows.set(sheet.id, new Axis(rowKey, sheet.rows.runs))
    this.#columns.set(sheet.id, new Axis(columnKey, sheet.columns.runs))
  }
}
