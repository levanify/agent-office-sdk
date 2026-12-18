import type { LastingNumberOf } from '@office/core'
import { columnLetters, columnPosition, quotedSheet, readSpot, type Box } from '../model/address.ts'
import type { AxisReader } from '../model/axis.ts'
import type { Area, Reference } from '../model/cell.ts'
import { mostColumns, mostRows, type SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { SheetWords } from './formula-tokens.ts'

type Fixed = Reference['fixed']
export type Shape = Reference['shape']

function span<Name extends string>(axis: AxisReader<Name>, from: LastingNumberOf<Name>, to: LastingNumberOf<Name>): readonly [number, number] | undefined {
  const a = axis.positionOf(from), b = axis.positionOf(to)
  if (a !== undefined && b !== undefined) return a <= b ? [a, b] : [b, a]
  const turned = (axis.orderOf(from) ?? 0) > (axis.orderOf(to) ?? 0), first = axis.nearest(turned ? to : from, 'down'), last = axis.nearest(turned ? from : to, 'up')
  const start = first === undefined ? undefined : axis.positionOf(first), end = last === undefined ? undefined : axis.positionOf(last)
  return start === undefined || end === undefined || start > end ? undefined : [start, end]
}
export function boxOfReference(sheet: SheetReader, { shape, area }: Pick<Reference, 'shape' | 'area'>): Box | undefined {
  if (shape === 'cell') {
    const row = sheet.rows.positionOf(area.fromRow), column = sheet.columns.positionOf(area.fromColumn)
    return row === undefined || column === undefined ? undefined : { fromRow: row, fromColumn: column, toRow: row, toColumn: column }
  }
  const rows = shape === 'columns' ? [1, sheet.rows.length] as const : span(sheet.rows, area.fromRow, area.toRow), columns = shape === 'rows' ? [1, sheet.columns.length] as const : span(sheet.columns, area.fromColumn, area.toColumn)
  return rows === undefined || columns === undefined ? undefined : { fromRow: rows[0], toRow: rows[1], fromColumn: columns[0], toColumn: columns[1] }
}
export function areaOfBox(sheet: SheetReader, box: Box): Area | undefined {
  const fromRow = sheet.rows.keyAt(box.fromRow), toRow = sheet.rows.keyAt(box.toRow), fromColumn = sheet.columns.keyAt(box.fromColumn), toColumn = sheet.columns.keyAt(box.toColumn)
  return fromRow === undefined || toRow === undefined || fromColumn === undefined || toColumn === undefined ? undefined : { fromRow, fromColumn, toRow, toColumn }
}
const turned = (fixed: Fixed, rows: boolean, columns: boolean): Fixed => ({
  fromRow: rows ? fixed.toRow : fixed.fromRow, toRow: rows ? fixed.fromRow : fixed.toRow, fromColumn: columns ? fixed.toColumn : fixed.fromColumn, toColumn: columns ? fixed.fromColumn : fixed.toColumn,
})
function fixedIn(text: string, shape: Shape): Fixed {
  const [from = '', to = from] = text.split(':')
  const row = (part: string): boolean => /\$\d/.test(part), column = (part: string): boolean => part.startsWith('$')
  if (shape === 'rows') return { fromRow: row(from), toRow: row(to), fromColumn: true, toColumn: true }
  if (shape === 'columns') return { fromRow: true, toRow: true, fromColumn: column(from), toColumn: column(to) }
  return { fromRow: row(from), toRow: row(to), fromColumn: column(from), toColumn: column(to) }
}
export function readReference(text: string, own: SheetReader, named: { readonly sheet: SheetId; readonly last: SheetId | undefined; readonly on: SheetReader } | undefined): Reference | undefined {
  const spot = readSpot(text), box = spot?.box, on = named?.on ?? own
  if (box === undefined) return undefined
  const area = areaOfBox(on, spot?.whole === 'rows' ? { ...box, toColumn: on.columns.length } : spot?.whole === 'columns' ? { ...box, toRow: on.rows.length } : box)
  if (area === undefined) return undefined
  const tall = box.fromRow === 1 && box.toRow === mostRows, wide = box.fromColumn === 1 && box.toColumn === mostColumns, colon = text.includes(':')
  const shape: Shape = spot?.whole === 'rows' || wide && colon ? 'rows' : spot?.whole === 'columns' || tall ? 'columns' : colon ? 'range' : 'cell'
  const fixed = fixedIn(text, shape), [from, to] = text.split(':')
  const rows = to !== undefined && rowIn(from) > rowIn(to), columns = to !== undefined && columnIn(from) > columnIn(to)
  return { sheet: named?.sheet, lastSheet: named?.last, shape, area, fixed: rows || columns ? turned(fixed, rows, columns) : fixed }
}
const rowIn = (corner: string | undefined): number => Number(/\d+/.exec(corner ?? '')?.[0] ?? 0)
const columnIn = (corner: string | undefined): number => columnPosition(/[A-Za-z]+/.exec(corner ?? '')?.[0] ?? '')

const prefixed = (words: string): string => `${words}!`
export function writePrefix(book: WorkbookReader, { sheet, lastSheet }: Reference): string | undefined {
  if (sheet === undefined) return ''
  const first = book.sheet(sheet), last = lastSheet === undefined ? undefined : book.sheet(lastSheet)
  if (first === undefined || lastSheet !== undefined && last === undefined) return undefined
  if (last === undefined) return prefixed(quotedSheet(first.name))
  const plain = quotedSheet(first.name) === first.name && quotedSheet(last.name) === last.name
  return prefixed(plain ? `${first.name}:${last.name}` : `'${first.name.replaceAll("'", "''")}:${last.name.replaceAll("'", "''")}'`)
}
export function writeSheetWords({ book, first, last }: SheetWords): string {
  const names = `${book === undefined ? '' : `[${book}]`}${first}${last === undefined ? '' : `:${last}`}`
  const plain = [first, last].every((n) => n === undefined || n === '' || quotedSheet(n) === n) && (book === undefined || /^[\w.]+$/.test(book))
  return prefixed(plain ? names : `'${names.replaceAll("'", "''")}'`)
}
export function writeReference(book: WorkbookReader, own: SheetReader, reference: Reference): string {
  const prefix = writePrefix(book, reference), on = reference.sheet === undefined ? own : book.sheet(reference.sheet), box = on === undefined ? undefined : boxOfReference(on, reference), { fixed } = reference
  if (prefix === undefined || box === undefined) return '#REF!'
  const row = (position: number, still: boolean): string => `${still ? '$' : ''}${position}`, column = (position: number, still: boolean): string => `${still ? '$' : ''}${columnLetters(position)}`
  switch (reference.shape) {
    case 'cell': return `${prefix}${column(box.fromColumn, fixed.fromColumn)}${row(box.fromRow, fixed.fromRow)}`
    case 'rows': return `${prefix}${row(box.fromRow, fixed.fromRow)}:${row(box.toRow, fixed.toRow)}`
    case 'columns': return `${prefix}${column(box.fromColumn, fixed.fromColumn)}:${column(box.toColumn, fixed.toColumn)}`
    case 'range': return `${prefix}${column(box.fromColumn, fixed.fromColumn)}${row(box.fromRow, fixed.fromRow)}:${column(box.toColumn, fixed.toColumn)}${row(box.toRow, fixed.toRow)}`
  }
}
export function moveReference(reference: Reference, by: { readonly rows: number; readonly columns: number }, from: SheetReader, to: SheetReader): Reference | undefined {
  const { shape, fixed } = reference, box = boxOfReference(from, reference)
  if (box === undefined) return undefined
  const down = shape === 'columns' ? 0 : by.rows, right = shape === 'rows' ? 0 : by.columns
  const a = box.fromRow + (fixed.fromRow ? 0 : down), b = box.toRow + ((shape === 'cell' ? fixed.fromRow : fixed.toRow) ? 0 : down)
  const c = box.fromColumn + (fixed.fromColumn ? 0 : right), d = box.toColumn + ((shape === 'cell' ? fixed.fromColumn : fixed.toColumn) ? 0 : right)
  const area = areaOfBox(to, { fromRow: Math.min(a, b), toRow: shape === 'columns' ? to.rows.length : Math.max(a, b), fromColumn: Math.min(c, d), toColumn: shape === 'rows' ? to.columns.length : Math.max(c, d) })
  return area === undefined ? undefined : { ...reference, area, fixed: turned(fixed, a > b, c > d) }
}
