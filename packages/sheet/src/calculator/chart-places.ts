import type { PlacesOf } from '@office/draw'
import { columnLetters, quotedSheet } from '../model/address.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxesOf, seenPlaces, shownReference } from './chart-cells.ts'

const at = (row: number, column: number): string => `$${columnLetters(column)}$${row}`
export const placeIn = (sheet: SheetReader, fromRow: number, fromColumn: number, toRow = fromRow, toColumn = fromColumn): string => `${quotedSheet(sheet.name)}!${at(fromRow, fromColumn)}${fromRow === toRow && fromColumn === toColumn ? '' : `:${at(toRow, toColumn)}`}`
function runsIn(places: readonly number[]): readonly (readonly [number, number])[] {
  const runs: [number, number][] = []
  for (const p of places) { const last = runs.at(-1); if (last !== undefined && last[1] === p - 1) last[1] = p; else runs.push([p, p]) }
  return runs
}
function codeAt(book: WorkbookReader, sheet: SheetReader, row: number, column: number): string | undefined {
  const rowKey = sheet.rows.keyAt(row), columnKey = sheet.columns.keyAt(column), cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey)
  return typeof cell?.typed !== 'number' && cell?.formula === undefined ? undefined : book.style(cell.style).numberFormat
}
export function placesOf(book: WorkbookReader, text: string, onlyVisible: boolean): PlacesOf | undefined {
  const parts = boxesOf(book, text)?.map(({ sheet, box }) => {
    const { none, rows, columns, hiddenRows, hiddenColumns } = seenPlaces(sheet, box, onlyVisible)
    const hidden = none ? [placeIn(sheet, box.fromRow, box.fromColumn, box.toRow, box.toColumn)] : [...runsIn(hiddenRows).map(([a, b]) => placeIn(sheet, a, box.fromColumn, b, box.toColumn)), ...runsIn(hiddenColumns).map(([a, b]) => placeIn(sheet, box.fromRow, a, box.toRow, b))]
    return { cells: rows.map((r) => columns.map((c) => (none ? undefined : placeIn(sheet, r, c)))), formats: rows.map((r) => columns.map((c) => codeAt(book, sheet, r, c))), hidden, across: rows.length === 1 && columns.length > 1 }
  })
  if (parts === undefined || parts.length === 0) return undefined
  const hidden = parts.flatMap((p) => p.hidden), down = parts.length === 1 || (!parts.some((p) => p.across) && parts.some((p) => p.cells.length > 1))
  return { all: shownReference(text, book), hidden, cells: down ? parts.flatMap((p) => p.cells) : [parts.flatMap((p) => p.cells.flat())], formats: down ? parts.flatMap((p) => p.formats) : [parts.flatMap((p) => p.formats.flat())] }
}
