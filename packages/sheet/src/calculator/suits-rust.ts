import type { WorkbookReader } from '../model/workbook.ts'

function hasFormulas({ sheets }: WorkbookReader, least: number): boolean {
  let found = 0
  for (const sheet of sheets)
    for (const [, row] of sheet.filledRows)
      for (const [, cell] of row) {
        if (found >= least) return true
        if (cell.formula !== undefined || cell.spilledFrom !== undefined) found++
      }
  return found >= least
}
export const suitsRust = (book: WorkbookReader, least: number): boolean => suits(book) && hasFormulas(book, least)
const suits = ({ calculation, sheets }: WorkbookReader): boolean =>
  !calculation.date1904 &&
  !calculation.precisionAsShown &&
  calculation.currencyRegion !== 'GB' &&
  sheets.every((sheet) => sheet.rows.untouched && sheet.columns.untouched)
