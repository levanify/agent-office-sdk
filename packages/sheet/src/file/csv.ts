import { NotAnOfficeFile } from '@office/ooxml'
import { NumberFormats } from '@office/draw'
import type { Cell } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { csvRows, csvSeparator, csvText } from './csv-text.ts'
import { decimalMark, guardedText, valueIn } from './csv-values.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { markedValue, shownText } from './what-leaves.ts'

const most = { rows: 1_048_576, columns: 16_384 } as const, newline = '\r\n', mostFields = 20_000_000
export class TooFarApart extends Error {}
export function writeCsv(book: WorkbookReader, sheet: SheetId): string {
  const on = book.sheet(sheet)
  if (on === undefined) throw new Error('This sheet is not in the workbook')
  const formats = new NumberFormats({ date1904: book.calculation.date1904 }), rows = new Map<number, Map<number, string>>()
  let lastRow = 0, lastColumn = 0
  for (const [rowKey, cells] of on.filledRows) {
    const row = on.rows.positionOf(rowKey)
    if (row === undefined) continue
    for (const [columnKey, cell] of cells) {
      const column = on.columns.positionOf(columnKey), text = fieldFor(cell, book.style(cell.style).numberFormat, formats)
      if (column === undefined || text === '') continue
      const line = rows.get(row) ?? new Map<number, string>()
      line.set(column, text)
      rows.set(row, line)
      lastRow = Math.max(lastRow, row)
      lastColumn = Math.max(lastColumn, column)
    }
  }
  if (lastRow * lastColumn > mostFields) throw new TooFarApart(`The filled cells of this sheet lie too far apart for a CSV. It would have ${lastRow} rows of ${lastColumn} fields. Move the far cells closer, or download the Excel file`)
  const lines: string[] = []
  for (let row = 1; row <= lastRow; row++) { const line = rows.get(row), fields: string[] = []; for (let column = 1; column <= lastColumn; column++) fields.push(line?.get(column) ?? ''); lines.push(fields.join(',') + newline) }
  return lines.join('')
}
const quoted = (text: string): string => (/[",\r\n]|^\s|\s$/.test(text) ? `"${text.replaceAll('"', '""')}"` : text)
function fieldFor(cell: Cell, format: string, formats: NumberFormats): string {
  const value = markedValue(cell)
  if (typeof value === 'string') return value === '' ? '""' : quoted(guardedText(value))
  return typeof value === 'number' && formats.isDate(format) ? quoted(dateText(value, format, formats)) : shownText(value)
}
function dateText(value: number, format: string, formats: NumberFormats): string {
  const days = formats.code(format).sections[0]?.pieces.some((p) => p.kind === 'date' && (p.letter === 'y' || p.letter === 'd')) === true, shown = formats.show(value, days ? Number.isInteger(value) ? 'yyyy-mm-dd' : 'yyyy-mm-dd hh:mm:ss' : format)
  return shown.impossible || shown.text.startsWith('#') ? String(value) : shown.text
}

export function readCsv(bytes: Uint8Array, title: string): Workbook {
  const text = csvText(bytes), { separator, from } = csvSeparator(text), rows = csvRows(text, from, separator, most.rows + 1), book = emptyWorkbook(title), [sheet] = book.sheets, formats = new Map<string, number>()
  if (rows.length > most.rows || rows.some((r) => r.length > most.columns)) throw new NotAnOfficeFile('This file has more rows or columns than a sheet can hold')
  if (sheet === undefined) throw new Error('The empty workbook has no sheet')
  const mark = decimalMark(rows.map((r) => r.flatMap((f) => (f.text.length < 40 ? [f.text] : []))), separator)
  const styleFor = (format: string | undefined): number => {
    const known = format === undefined ? 0 : formats.get(format)
    if (known !== undefined || format === undefined) return known ?? 0
    const made = book.numberOfStyle(CellStyle.parse({ ...plainStyle(), numberFormat: format }))
    formats.set(format, made)
    return made
  }
  for (const [r, fields] of rows.entries()) for (const [c, field] of fields.entries()) {
    const { value, format } = valueIn(field.text, field.quoted, mark), row = sheet.rows.keyAt(r + 1), column = sheet.columns.keyAt(c + 1)
    if (value === null || row === undefined || column === undefined) continue
    sheet.putCell(row, column, { typed: value, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style: styleFor(format) })
  }
  return book
}
