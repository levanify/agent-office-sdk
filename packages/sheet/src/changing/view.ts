import type { LastingNumberOf } from '@office/core'
import { Axis } from '../model/axis.ts'
import { columnKey, rowKey, type SheetId } from '../model/ids.ts'
import type { Made, SheetReader, WorkbookReader } from '../model/workbook.ts'

type Axes = Pick<SheetReader, 'rows' | 'columns'>
export function sheetWith(sheet: SheetReader, { rows, columns }: Axes, name = sheet.name): SheetReader {
  return {
    id: sheet.id, name, rows, columns, visibility: sheet.visibility, rowSizes: sheet.rowSizes, columnSizes: sheet.columnSizes, parts: sheet.parts, part: sheet.part,
    cell: sheet.cell, cellsIn: sheet.cellsIn, get filledRows() { return sheet.filledRows }, get used() { return sheet.used },
  }
}
export function bookWith(book: WorkbookReader, sheets: readonly SheetReader[], named: (name: string) => SheetReader | undefined = book.sheetNamed): WorkbookReader {
  const byId = new Map(sheets.map((s) => [s.id, s]))
  return {
    kind: 'sheet', title: book.title, sheets, sheet: (id) => byId.get(id), sheetNamed: named, styles: book.styles, style: book.style, names: book.names, calculation: book.calculation, outside: book.outside, theme: book.theme,
    unknownParts: book.unknownParts, keptPart: book.keptPart, keptPaths: book.keptPaths, changedHere: book.changedHere, originalDoubt: book.originalDoubt, seen: book.seen, overlaps: book.overlaps,
    margin: book.margin, calculator: book.calculator, anchorFor: book.anchorFor, addressOf: book.addressOf,
  }
}
export const axesNow = (sheet: SheetReader): Axes => ({ rows: new Axis(rowKey, sheet.rows.runs), columns: new Axis(columnKey, sheet.columns.runs) })

function madeLines<Name extends 'RowKey' | 'ColumnKey'>(axis: Axis<Name>, keys: readonly (LastingNumberOf<Name> | undefined)[], key: (n: number) => LastingNumberOf<Name>): Axis<Name> {
  const fresh = keys.filter((k) => k !== undefined).filter((k) => axis.orderOf(k) === undefined), before = axis.keyAt(axis.length - fresh.length)
  if (before !== undefined && fresh.length > 0) axis.insert(before, fresh.map((first) => ({ first, count: key(1) })))
  return axis
}
const changed = (book: WorkbookReader): boolean => book.seen !== undefined && (book.seen.made.length > 0 || book.sheets.some((s) => book.seen?.rows(s.id) !== undefined) || book.seen.sheets.some((s) => book.sheet(s.id)?.name !== s.name) || book.seen.sheets.length !== book.sheets.length)

export function asSeen(book: WorkbookReader, own: readonly Made[] = []): WorkbookReader {
  const { seen } = book
  if (own.length === 0 && (seen === undefined || !changed(book))) return book
  const names = new Map(seen?.sheets.map((s) => [s.id, s.name])), everything = [...(seen?.made ?? []), ...own]
  const made = (id: SheetId): readonly Made[] => everything.filter((m) => m.sheet === id)
  const sheets = book.sheets.map((sheet) => {
    const rows = new Axis(rowKey, (seen?.rows(sheet.id) ?? sheet.rows).runs), columns = new Axis(columnKey, (seen?.columns(sheet.id) ?? sheet.columns).runs), here = made(sheet.id)
    return sheetWith(sheet, { rows: madeLines(rows, here.map((m) => m.row), rowKey), columns: madeLines(columns, here.map((m) => m.column), columnKey) }, names.get(sheet.id) ?? sheet.name)
  })
  return bookWith(book, sheets, (name) => { const wanted = name.toLowerCase(), now = book.sheetNamed(name); return sheets.find((s) => s.name.toLowerCase() === wanted) ?? sheets.find((s) => s.id === now?.id) })
}
