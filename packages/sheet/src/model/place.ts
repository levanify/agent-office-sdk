import { placeFrom, type Gap, type Place } from '@office/core'
import type { Area } from './cell.ts'
import { columnName, columnNamed, rowName, rowNamed, type ColumnKey, type RowKey, type SheetId, type TableId } from './ids.ts'
import type { Spot } from './address.ts'
import type { SheetReader } from './workbook.ts'

export type Whole = Spot['whole']
const fromEdge = '*:'
export function areaName(sheet: SheetId, area: Area, whole: Whole = 'cells'): string {
  if (whole === 'sheet') return sheet
  const rows = whole === 'columns' ? '*' : `${rowName(area.fromRow)}:${rowName(area.toRow)}`, columns = whole === 'rows' ? '*' : `${columnName(area.fromColumn)}:${columnName(area.toColumn)}`
  return `${sheet}/${rows}/${columns}`
}
export const placeOfArea = (sheet: SheetId, area: Area, whole: Whole = 'cells'): Place => placeFrom(areaName(sheet, area, whole))
export const placeOfScenarios = (sheet: SheetId): Place => placeFrom(sheet + '/scenarios')
export const placeOfCell = (sheet: SheetId, row: RowKey, column: ColumnKey): Place => placeOfArea(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
export const placeFromCorner = (sheet: SheetId, { toRow, toColumn }: Area, whole: Whole = 'cells'): Place => placeFrom(`${sheet}/${whole === 'columns' ? '*' : `${fromEdge}${rowName(toRow)}`}/${whole === 'rows' ? '*' : `${fromEdge}${columnName(toColumn)}`}`)
export const placeOfRows = (sheet: SheetId, from: RowKey, to: RowKey = from): Place => placeFrom(`${sheet}/${rowName(from)}:${rowName(to)}/*`)
export const placeOfColumns = (sheet: SheetId, from: ColumnKey, to: ColumnKey = from): Place => placeFrom(`${sheet}/*/${columnName(from)}:${columnName(to)}`)

const layers = { numbers: '/numbers', notes: '/note', edges: '/edges' } as const
export const placeOfNumbers = (sheet: SheetId, area: Area): Place => placeFrom(`${placeOfArea(sheet, area)}${layers.numbers}`)
export const placeOfNotes = (sheet: SheetId, area: Area): Place => placeFrom(`${placeOfArea(sheet, area)}${layers.notes}`)
export const placeOfEdges = (sheet: SheetId, area: Area): Place => placeFrom(`${placeOfArea(sheet, area)}${layers.edges}`)
export const placeOfAllNotes = (sheet: SheetId): Place => placeFrom(`${sheet}${layers.notes}`)
export const placeOfNote = (sheet: SheetId, row: RowKey, column: ColumnKey): Place => placeOfNotes(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
export const placeOfTable = (sheet: SheetId, table: TableId): Place => placeFrom(`${sheet}/tables/${table}`)
export const placeOfHeading = (table: TableId, name: string): Place => placeFrom(`headings/${table}/${encodeURIComponent(name.toLowerCase())}`)
export const placeOfDefined = (name: string): Place => placeFrom(`names/${name.toLowerCase()}`)

export interface Lines<Key> { readonly from: Key; readonly to: Key }
export interface NamedArea { readonly sheet: string; readonly rows: Lines<RowKey> | undefined; readonly columns: Lines<ColumnKey> | undefined; readonly whole: Whole }
function lines<Key>(text: string | undefined, named: (text: string) => Key | undefined): Lines<Key> | undefined {
  const [first, second] = (text ?? '').split(':'), from = named(first ?? ''), to = second === undefined ? from : named(second)
  return from === undefined || to === undefined ? undefined : { from, to }
}
export function readAreaName(text: string): NamedArea | undefined {
  const [sheet = '', rowText, columnText, more] = text.split('/')
  if (!sheet.startsWith('w_') || more !== undefined) return undefined
  if (rowText === undefined) return { sheet, rows: undefined, columns: undefined, whole: 'sheet' }
  const rows = lines(rowText, rowNamed), columns = lines(columnText, columnNamed), allRows = rowText === '*', allColumns = columnText === '*'
  if (rows === undefined && !allRows || columns === undefined && !allColumns) return undefined
  return { sheet, rows, columns, whole: allRows ? (allColumns ? 'sheet' : 'columns') : allColumns ? 'rows' : 'cells' }
}

interface Spread { readonly from: number; readonly to: number }
interface Placed { readonly sheet: string; readonly layer: 'cells' | keyof typeof layers; readonly rows: Spread; readonly columns: Spread }
const everywhere = { from: -Infinity, to: Infinity } as const

export class PlaceIndex {
  readonly #sheet: (id: string) => SheetReader | undefined
  readonly #known = new Map<string, Placed | 'other'>()
  constructor(sheet: (id: string) => SheetReader | undefined) { this.#sheet = sheet }
  clear(): void { this.#known.clear() }
  overlaps(a: Place | Gap, b: Place): boolean {
    if (typeof a !== 'string') return this.#inside(a, b)
    if (a === b) return true
    const one = this.#placed(a), two = this.#placed(b)
    if (one === 'other' || two === 'other') return a.startsWith(`${b}/`) || b.startsWith(`${a}/`)
    return one.sheet === two.sheet && one.layer === two.layer && one.rows.from <= two.rows.to && two.rows.from <= one.rows.to && one.columns.from <= two.columns.to && two.columns.from <= one.columns.to
  }
  #inside([above, below]: Gap, place: Place): boolean {
    const range = this.#placed(place), before = above === 'start' ? undefined : this.#placed(above), after = below === 'end' ? undefined : this.#placed(below)
    if (range === 'other' || before === 'other' || after === 'other') return false
    const side = before ?? after
    if (side === undefined || side.sheet !== range.sheet) return false
    if (side.rows === everywhere && side.columns === everywhere) return true
    const way = side.columns === everywhere ? 'rows' : 'columns', { from, to } = range[way]
    return (before === undefined ? from === -Infinity : from <= before[way].from) && (after === undefined ? to === Infinity : to >= after[way].to)
  }
  #placed(place: string): Placed | 'other' {
    const known = this.#known.get(place)
    if (known !== undefined) return known
    const layer = place.endsWith(layers.numbers) ? 'numbers' as const : place.endsWith(layers.notes) ? 'notes' as const : place.endsWith(layers.edges) ? 'edges' as const : 'cells' as const, corner = place.includes(fromEdge), named = readAreaName(corner ? place.replaceAll(fromEdge, '') : layer === 'cells' ? place : place.slice(0, -layers[layer].length)), sheet = named === undefined ? undefined : this.#sheet(named.sheet)
    const made = named === undefined ? 'other' : { sheet: named.sheet, layer, rows: spread(named.rows, sheet?.rows.orderOf, corner), columns: spread(named.columns, sheet?.columns.orderOf, corner) }
    this.#known.set(place, made)
    return made
  }
}
function spread<Key>(named: Lines<Key> | undefined, orderOf: ((key: Key) => number | undefined) | undefined, corner: boolean): Spread {
  const from = named === undefined ? undefined : orderOf?.(named.from), to = named === undefined ? undefined : orderOf?.(named.to)
  return from === undefined || to === undefined ? everywhere : { from: corner ? -Infinity : Math.min(from, to), to: Math.max(from, to) }
}
export const placeOfName = (sheet: string): Place => placeFrom(`sheetnames/${sheet.toLowerCase()}`)
