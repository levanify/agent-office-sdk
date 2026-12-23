import type { Reading } from '../changing/typed-text.ts'
import { textForTyping } from '../changing/typed-text.ts'
import { writeFormula } from '../calculator/formula-text.ts'
import { hidesFormula } from '../model/hidden-formula.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Spot } from './states/choosing.ts'

const daysFirst = (): boolean => {
  const parts = new Intl.DateTimeFormat().formatToParts(new Date(2026, 10, 22))
  return parts.findIndex((p) => p.type === 'day') < parts.findIndex((p) => p.type === 'month')
}
export function styleAt(sheet: SheetReader, { row, column }: Spot): number {
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column)
  if (r === undefined || c === undefined) return 0
  return sheet.cell(r, c)?.style ?? sheet.rowSizes.get(r)?.style ?? sheet.columnSizes.get(c)?.style ?? 0
}
export const readingAt = (book: WorkbookReader, sheet: SheetReader, spot: Spot): Reading => ({
  format: book.style(styleAt(sheet, spot)).numberFormat,
  date1904: book.calculation.date1904,
  dayFirst: daysFirst(),
  year: new Date().getFullYear(),
})
export function wordsOfCell(book: WorkbookReader, sheet: SheetReader, spot: Spot): string {
  const row = sheet.rows.keyAt(spot.row),
    column = sheet.columns.keyAt(spot.column),
    cell = row === undefined || column === undefined ? undefined : sheet.cell(row, column)
  if (cell === undefined || row === undefined || column === undefined) return ''
  const from = cell.spilledFrom,
    source = from === undefined ? cell : sheet.cell(from.row, from.column)
  if (source?.formula !== undefined) {
    const at =
        from === undefined
          ? spot
          : {
              row: sheet.rows.positionOf(from.row) ?? spot.row,
              column: sheet.columns.positionOf(from.column) ?? spot.column,
            },
      text = writeFormula(source.formula, { book, sheet, ...at })
    return text.startsWith('=') ? text : `=${text}`
  }
  return textForTyping(cell.typed, book.style(cell.style).quoted === true, readingAt(book, sheet, spot))
}
export function wordsSeen(book: WorkbookReader, sheet: SheetReader, spot: Spot): string | undefined {
  const row = sheet.rows.keyAt(spot.row),
    column = sheet.columns.keyAt(spot.column),
    cell = row === undefined || column === undefined ? undefined : sheet.cell(row, column),
    from = cell?.spilledFrom
  if (cell === undefined) return ''
  const origin = from === undefined ? cell : sheet.cell(from.row, from.column)
  return hidesFormula(book, sheet, cell.style) || (origin !== undefined && hidesFormula(book, sheet, origin.style))
    ? undefined
    : wordsOfCell(book, sheet, spot)
}
export const typedIsHidden = 'What was typed in this cell is hidden'
export const hiddenFormulaAt = (book: WorkbookReader, sheet: SheetReader, spot: Spot): boolean =>
  wordsSeen(book, sheet, spot) === undefined && wordsOfCell(book, sheet, spot).startsWith('=')
