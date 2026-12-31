import { Result, Schema } from 'effect'
import { ownData, type DelimitedOutput, type DelimitedInput } from '@office/core'
import { notOffice } from '@office/ooxml'
import { NumberFormats } from '@office/draw'
import type { Cell } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { CellStyle, plainStyle } from '../model/style.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { csvRows, csvSeparator, csvText, mustQuote, writtenQuoted, type CsvField } from './csv-text.ts'
import { type DecimalMark, decimalMark, guardedText, readsAsValue, valueIn } from './csv-values.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import { markedValue, shownText } from './what-leaves.ts'
const readCellStyle = ownData(CellStyle)

const most = { rows: 1_048_576, columns: 16_384 } as const,
  newline = '\r\n',
  mostFields = 20_000_000
export class TooFarApart extends Schema.TaggedError<TooFarApart, { readonly brand: unique symbol }>()('TooFarApart', {
  message: Schema.String,
}) {}
function selectedMark(settings: DelimitedOutput | undefined): DecimalMark | undefined {
  return settings === undefined ? undefined : { mark: settings.locale === 'de-DE' ? ',' : '.', grouping: true }
}
export function writeCsv(
  book: WorkbookReader,
  sheet: SheetId,
  separator: ',' | '\t' = ',',
  settings?: DelimitedOutput,
): Result.Result<string, TooFarApart> {
  const on = book.sheet(sheet)
  if (on === undefined) throw new Error('This sheet is not in the workbook')
  const formats = new NumberFormats({ date1904: book.calculation.date1904 }),
    rows = new Map<number, Map<number, string>>(),
    selected = selectedMark(settings),
    quotesMatter =
      selected === undefined &&
      [...on.filledRows.values()].some((cells) =>
        [...cells.values()].some((cell) => {
          const value = markedValue(cell)
          return typeof value === 'string' && isPlain(value)
        }),
      )
  let lastRow = 0,
    lastColumn = 0
  for (const [rowKey, cells] of on.filledRows) {
    const row = on.rows.positionOf(rowKey)
    if (row === undefined) continue
    for (const [columnKey, cell] of cells) {
      const column = on.columns.positionOf(columnKey),
        text = fieldFor(cell, book.style(cell.style).numberFormat, formats, quotesMatter, selected)
      if (column === undefined || text === '') continue
      const line = rows.get(row) ?? new Map<number, string>()
      line.set(column, text)
      rows.set(row, line)
      lastRow = Math.max(lastRow, row)
      lastColumn = Math.max(lastColumn, column)
    }
  }
  if (lastRow * lastColumn > mostFields)
    return Result.fail(
      new TooFarApart({
        message: `The filled cells of this sheet lie too far apart for a CSV. It would have ${lastRow} rows of ${lastColumn} fields. Move the far cells closer, or download the Excel file`,
      }),
    )
  const lines: string[] = []
  for (let row = 1; row <= lastRow; row++) {
    const line = rows.get(row),
      fields: string[] = []
    for (let column = 1; column <= lastColumn; column++) fields.push(line?.get(column) ?? '')
    lines.push(fields.join(separator) + newline)
  }
  return Result.succeed(lines.join(''))
}
const isPlain = (text: string): boolean => text !== '' && !mustQuote(text) && !readsAsValue(text)
const quoted = (text: string): string => (mustQuote(text) ? writtenQuoted(text) : text)
function fieldFor(
  cell: Cell,
  format: string,
  formats: NumberFormats,
  quotesMatter: boolean,
  selected?: DecimalMark,
): string {
  const value = markedValue(cell)
  if (typeof value === 'number') {
    const text = formats.isDate(format) ? dateText(value, format, formats) : numberText(value)
    return selected?.mark === ',' ? quoted(text.replace('.', ',')) : text
  }
  if (typeof value !== 'string') return shownText(value)
  if (value === '' || (quotesMatter && !mustQuote(value) && readsAsValue(value))) return writtenQuoted(value)
  return quoted(readsAsValue(value, selected) ? `'${value}` : guardedText(value, selected))
}
const numberText = (value: number): string => {
  const text = String(value)
  return readsAsValue(text) ? text : value.toExponential()
}
function dateText(value: number, format: string, formats: NumberFormats): string {
  const days =
      formats
        .code(format)
        .sections[0]?.pieces.some((p) => p.kind === 'date' && (p.letter === 'y' || p.letter === 'd')) === true,
    time = Number.isInteger(Math.round(value * 86_400) / 60) ? '[hh]:mm' : '[hh]:mm:ss',
    { text } = formats.show(value, days ? (Number.isInteger(value) ? 'yyyy-mm-dd' : 'yyyy-mm-dd hh:mm:ss') : time)
  return readsAsValue(text) ? text : numberText(value)
}
const hasMark = (bytes: Uint8Array): boolean => bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
function quotesMatterIn(rows: readonly (readonly CsvField[])[]): boolean {
  let plain = false
  for (const row of rows)
    for (const { text, quoted: inQuotes } of row) {
      if (text === '') continue
      const isValue = readsAsValue(text)
      if (inQuotes && mustQuote(text) === isValue) return false
      if (!inQuotes && !isValue) plain = true
    }
  return plain
}

export function readCsv(bytes: Uint8Array, title: string, preferred?: '\t', settings?: DelimitedInput): Workbook {
  const text = csvText(bytes, settings?.encoding),
    requested = settings === undefined ? preferred : settings.delimiter === 'tab' ? '\t' : ',',
    { separator, from } = csvSeparator(text, requested)
  if (settings !== undefined && requested !== separator)
    notOffice('The selected delimiter conflicts with the separator in the file')
  const rows = csvRows(text, from, separator, most.rows + 1),
    book = emptyWorkbook(title),
    [sheet] = book.sheets,
    formats = new Map<string, number>()
  if (rows.length > most.rows || rows.some((r) => r.length > most.columns))
    notOffice('This file has more rows or columns than a sheet can hold')
  if (sheet === undefined) throw new Error('The empty workbook has no sheet')
  const selected = selectedMark(settings),
    quotesMatter =
      selected === undefined && (separator === ',' || separator === '\t') && hasMark(bytes) && quotesMatterIn(rows),
    mark =
      selected ??
      decimalMark(
        rows.map((r) => r.flatMap((f) => (f.text.length < 40 ? [f.text] : []))),
        separator,
      )
  const styleFor = (format: string | undefined): number => {
    const known = format === undefined ? 0 : formats.get(format)
    if (known !== undefined || format === undefined) return known ?? 0
    const made = book.numberOfStyle(readCellStyle({ ...plainStyle(), numberFormat: format }))
    formats.set(format, made)
    return made
  }
  for (const [r, fields] of rows.entries())
    for (const [c, field] of fields.entries()) {
      const { value, format } =
          quotesMatter && field.quoted && !mustQuote(field.text)
            ? { value: field.text, format: undefined }
            : valueIn(field.text, field.quoted, mark, selected),
        row = sheet.rows.keyAt(r + 1),
        column = sheet.columns.keyAt(c + 1)
      if (value === null || row === undefined || column === undefined) continue
      sheet.putCell(row, column, {
        typed: value,
        rich: undefined,
        formula: undefined,
        result: undefined,
        spilledFrom: undefined,
        style: styleFor(format),
      })
    }
  return book
}
