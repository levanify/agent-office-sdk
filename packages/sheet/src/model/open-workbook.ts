import { UserText } from '@office/core'
import type { Margin, WritesMargin } from '@office/draw'
import { readSpot, writeBox, quotedSheet, type Box, type Spot } from './address.ts'
import type { Area, Cell, Result } from './cell.ts'
import { columnName, columnNamed, rowName, rowNamed, type ColumnKey, type RowKey, type SheetId } from './ids.ts'
import type { LineSize, SheetPartName, SheetParts } from './sheet-parts.ts'
import type { CellStyle, StyleTable } from './style.ts'
import { Sheet, type Calculation, type DefinedName, type OutsideBook, type SheetReader, type Theme, type Touched, type WorkbookReader, type WorkbookStart } from './workbook.ts'

export interface Found { readonly sheet: SheetReader; readonly box: Box; readonly area: Area; readonly whole: Spot['whole'] }

export class Workbook implements WorkbookReader, WritesMargin {
  readonly kind = 'sheet'
  readonly margin: Margin
  readonly theme: Theme
  readonly outside: readonly OutsideBook[]
  readonly originalDoubt: string | undefined
  readonly #styles: StyleTable
  readonly #kept: Map<string, Uint8Array>
  readonly #unknown: readonly string[]
  #title: string
  #sheets: readonly Sheet[]
  #names: readonly DefinedName[]
  #calculation: Calculation
  #cells: { readonly sheet: SheetId; readonly row: RowKey; readonly column: ColumnKey }[] = []
  #everything = true
  #changedHere: boolean
  constructor(start: WorkbookStart) {
    this.#title = start.title
    this.#sheets = start.sheets
    this.#styles = start.styles
    this.#names = start.names
    this.#calculation = start.calculation
    this.#kept = new Map(start.kept)
    this.#unknown = start.unknownParts
    this.#changedHere = start.changedHere
    this.margin = start.margin
    this.theme = start.theme
    this.outside = start.outside
    this.originalDoubt = start.originalDoubt
  }
  get title(): string { return this.#title }
  get sheets(): readonly Sheet[] { return this.#sheets }
  get styles(): readonly CellStyle[] { return this.#styles.all }
  get names(): readonly DefinedName[] { return this.#names }
  get calculation(): Calculation { return this.#calculation }
  get unknownParts(): readonly string[] { return this.#unknown }
  get keptPaths(): readonly string[] { return [...this.#kept.keys()] }
  get changedHere(): boolean { return this.#changedHere }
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
    const found = this.find(address)
    if (found === undefined) return undefined
    const { sheet, area, whole } = found
    return UserText.parse(whole === 'sheet' ? sheet.id : `${sheet.id}/${rowName(area.fromRow)}:${rowName(area.toRow)}/${columnName(area.fromColumn)}:${columnName(area.toColumn)}`)
  }
  readonly addressOf = (anchor: UserText): string | undefined => {
    const [id, rows, columns] = anchor.split('/'), sheet = this.#sheets.find((s) => s.id === id)
    if (sheet === undefined) return undefined
    if (rows === undefined || columns === undefined) return quotedSheet(sheet.name)
    const [fromRow, toRow] = rows.split(':').map(rowNamed), [fromColumn, toColumn] = columns.split(':').map(columnNamed)
    if (fromRow === undefined || fromColumn === undefined) return undefined
    const box = this.boxOf(sheet, { fromRow, fromColumn, toRow: toRow ?? fromRow, toColumn: toColumn ?? fromColumn })
    return box === undefined ? undefined : `${quotedSheet(sheet.name)}!${writeBox(box)}`
  }

  readonly rename = (title: string): string => { const before = this.#title; this.#title = title; return before }
  readonly numberOfStyle = (style: CellStyle): number => this.#styles.numberFor(style)
  readonly putCell = (sheet: SheetId, row: RowKey, column: ColumnKey, next: Cell | undefined): Cell | undefined => {
    const here = this.#must(sheet), before = here.putCell(row, column, next)
    this.#cells.push({ sheet, row, column })
    this.#changedHere = true
    return before
  }
  readonly putResult = (sheet: SheetId, row: RowKey, column: ColumnKey, result: Result | undefined): Result | undefined => {
    const here = this.#must(sheet), before = here.cell(row, column)
    if (before !== undefined) here.putCell(row, column, { ...before, result })
    return before?.result
  }
  readonly putPart = <Name extends SheetPartName>(sheet: SheetId, name: Name, next: SheetParts[Name]): SheetParts[Name] => {
    this.#changedHere = true
    return this.#must(sheet).putPart(name, next)
  }
  readonly putRowSize = (sheet: SheetId, row: RowKey, next: LineSize | undefined): LineSize | undefined => { this.#changedHere = true; return this.#must(sheet).putRowSize(row, next) }
  readonly putColumnSize = (sheet: SheetId, column: ColumnKey, next: LineSize | undefined): LineSize | undefined => { this.#changedHere = true; return this.#must(sheet).putColumnSize(column, next) }
  readonly putSheets = (next: readonly Sheet[]): readonly Sheet[] => { const before = this.#sheets; this.#sheets = next; this.moved(); return before }
  readonly putNames = (next: readonly DefinedName[]): readonly DefinedName[] => { const before = this.#names; this.#names = next; this.moved(); return before }
  readonly putCalculation = (next: Calculation): Calculation => { const before = this.#calculation; this.#calculation = next; this.moved(); return before }
  readonly putKept = (path: string, next: Uint8Array | undefined): Uint8Array | undefined => {
    const before = this.#kept.get(path)
    if (next === undefined) this.#kept.delete(path); else this.#kept.set(path, next)
    return before
  }
  readonly moved = (): void => { this.#everything = true; this.#changedHere = true }
  readonly takeTouched = (): Touched => {
    const touched = { cells: this.#cells, everything: this.#everything }
    this.#cells = []
    this.#everything = false
    return touched
  }
  #must(id: SheetId): Sheet {
    const sheet = this.sheet(id)
    if (sheet === undefined) throw new Error('That sheet is not in this workbook')
    return sheet
  }
}
