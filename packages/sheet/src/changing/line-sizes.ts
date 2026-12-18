import { placeFrom, type NonEmpty, type Refusal, type Touch } from '@office/core'
import type { Run } from '../model/axis.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import { columnKey, rowKey, type SheetId } from '../model/ids.ts'
import { digitOf, shownOfPixels } from '../model/column-width.ts'
import { placeOfColumns, placeOfRows } from '../model/place.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { formatNumber } from '@office/draw'
import { keepDrawings } from './geometry.ts'
import { amount } from './lasting.ts'
import { columnsIn, rowsIn } from './new-keys.ts'
import type { Recording } from './recording.ts'
import { missing, saysNo } from './refusing.ts'
import { columnBoxes, rowBoxes } from './said-lines.ts'
import { whyProtected } from './writing.ts'

export interface Lines { readonly sheet: SheetId; readonly rows?: readonly Run<'RowKey'>[] | undefined; readonly columns?: readonly Run<'ColumnKey'>[] | undefined }
export function linesCheck(book: WorkbookReader, { sheet: id, rows, columns }: Lines): Refusal<'deleted' | 'not_allowed'> | undefined {
  const sheet = book.sheet(id), there = sheet !== undefined && (rows === undefined || rowBoxes(sheet, rows) !== undefined) && (columns === undefined || columnBoxes(sheet, columns) !== undefined)
  return sheet === undefined || !there ? missing('One of those rows or columns') : saysNo(whyProtected(sheet, rows === undefined ? 'formatColumns' : 'formatRows', rows === undefined ? 'changing columns' : 'changing rows'))
}
export function linesTouches({ sheet, rows = [], columns = [] }: Lines): NonEmpty<Touch> {
  const all = [...rows.map((r) => placeOfRows(sheet, r.first, rowKey(r.first + r.count - 1))), ...columns.map((c) => placeOfColumns(sheet, c.first, columnKey(c.first + c.count - 1)))], [first = placeFrom(sheet), ...rest] = all
  return [{ writes: first, what: 'format' }, ...rest.map((writes) => ({ writes, what: 'format' as const }))]
}
export const plainSize = (): LineSize => ({ hidden: false, level: amount(0), folded: false })
const kept = (size: LineSize): LineSize | undefined => (size.size === undefined && !size.hidden && size.level === 0 && !size.folded && size.style === undefined ? undefined : size)
export function changeLines(to: Recording, { sheet: id, rows = [], columns = [] }: Lines, change: (size: LineSize, key: number, way: 'row' | 'column') => LineSize): void {
  const sheet = to.sheet(id)
  keepDrawings(to, id, () => {
    if (rows.length > 0) to.rowSizes(id, new Map(rowsIn(rows).map((key) => [key, kept(change(sheet.rowSizes.get(key) ?? plainSize(), key, 'row'))])))
    if (columns.length > 0) to.columnSizes(id, new Map(columnsIn(columns).map((key) => [key, kept(change(sheet.columnSizes.get(key) ?? plainSize(), key, 'column'))])))
  })
}
export const widthOfPoints = (book: WorkbookReader, points: number): number => Math.round(Math.max(0, shownOfPixels(points / 0.75, digitOf(book.style(0).font))) * 100) / 100

const narrow = /[iljtfrI.,:;'|!()[\]\s-]/, wide = /[mwMWOQGD@%]/
const letters = (text: string): number => { let sum = 0; for (const letter of text) sum += narrow.test(letter) ? 0.62 : wide.test(letter) ? 1.5 : letter > '\u2e7f' ? 2 : letter >= 'A' && letter <= 'Z' ? 1.18 : 1; return sum }
export function textWidth(book: WorkbookReader, cell: Cell): number {
  const { numberFormat, font, alignment } = book.style(cell.style), value = shownValue(cell), text = typeof value === 'object' && value !== null ? value.error : formatNumber(value, numberFormat, { date1904: book.calculation.date1904 }).text
  if (alignment.turn !== 0) return 0
  const longest = text.split(/\r?\n/).reduce((most, line) => Math.max(most, letters(line)), 0)
  return longest * (font.size / 11) * (font.bold ? 1.06 : 1) + 1 + alignment.indent
}
export function fittedWidth(book: WorkbookReader, sheet: SheetReader, column: number): number | undefined {
  let most = 0
  const merged = new Set(sheet.parts.merges.filter((m) => m.fromColumn !== m.toColumn).map((m) => `${m.fromRow}/${m.fromColumn}`))
  for (const [row, line] of sheet.filledRows) { const cell = line.get(columnKey(column)); if (cell !== undefined && !merged.has(`${row}/${column}`)) most = Math.max(most, textWidth(book, cell)) }
  return most === 0 ? undefined : Math.min(255, Math.round(most * 100) / 100)
}
