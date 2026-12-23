import type { ColumnKey, RowKey } from '../model/ids.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { plainColour } from '../model/plain-colour.ts'
import type { Colour } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { ConditionalStyles } from './conditional-styles.ts'
import { FormulaAnswers } from './formula-answers.ts'
import { TableLooks } from './table-looks.ts'

export function effectiveColours(book: WorkbookReader, sheet: SheetReader) {
  const colour = (value: Colour | undefined) => plainColour(value, book.theme)
  const tables = new TableLooks(book, sheet),
    rules = new ConditionalStyles(book, sheet, { colour }, new FormulaAnswers(book).ask)
  return (r: RowKey, c: ColumnKey, part: 'font' | 'fill'): string | undefined => {
    const row = sheet.rows.positionOf(r),
      column = sheet.columns.positionOf(c)
    if (row === undefined || column === undefined) return undefined
    const cell = sheet.cell(r, c),
      base = tables.dress(row, column, book.style(cell?.style ?? inheritedStyle(sheet, r, c)))
    const { font, fill } = rules.at(row, column, cell, base)?.style ?? base
    return part === 'font'
      ? (colour(font.colour) ?? '#000000')
      : fill.pattern === 'none'
        ? undefined
        : colour(fill.colour)
  }
}
