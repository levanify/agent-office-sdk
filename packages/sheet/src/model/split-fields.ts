import { Result } from 'effect'
import { readAs, isRefusal, refuse, splitFields, type Refusal, type SplitFields } from '@office/core'
import { columnLetters, readSpot, type Box } from './address.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader } from './workbook.ts'

interface Field {
  readonly row: number
  readonly column: number
  readonly r: RowKey
  readonly c: ColumnKey
  readonly text: string
  readonly collision: boolean
}
interface Plan {
  readonly sheet: SheetReader
  readonly source: ColumnKey
  readonly fields: readonly Field[]
}
type Wrong = Refusal<'invalid' | 'deleted' | 'not_allowed'>
const mostFields = 10_000

function parse(text: string, separator: string, quote: string, at: string): string[] | Wrong {
  const fields: string[] = []
  let value = '',
    inside = false,
    closed = false
  for (let i = 0; i < text.length;) {
    const char = text.charAt(i)
    if (!inside && text.startsWith(separator, i)) {
      fields.push(value)
      value = ''
      closed = false
      i += separator.length
    } else if (inside && char === quote && text.charAt(i + 1) === quote) {
      value += quote
      i += 2
    } else if (char === quote && inside) {
      closed = true
      inside = false
      i++
    } else if (char === quote && value === '' && !closed) {
      inside = true
      i++
    } else if (closed || char === quote) return refuse('invalid', 'Check the quotation marks in ' + at)
    else {
      value += char
      i++
    }
  }
  if (inside) return refuse('invalid', 'Close the quotation in ' + at)
  fields.push(value)
  return fields
}
export function planSplit(sheet: SheetReader, box: Box, options: SplitFields): Plan | Wrong {
  const parsed = readAs(splitFields, options)
  if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a delimiter and at most one quote character')
  const { delimiter, quote = '"', destination } = parsed.success
  if (quote !== '' && delimiter.includes(quote))
    return refuse('invalid', 'Choose a delimiter without the quote character')
  const source = sheet.columns.keyAt(box.fromColumn)
  if (source === undefined || box.fromColumn !== box.toColumn || box.toRow - box.fromRow >= mostFields)
    return refuse('invalid', 'Select up to 10,000 rows in one column')
  const to = destination === undefined ? undefined : readSpot(destination)
  if (
    destination !== undefined &&
    (to?.box === undefined ||
      to.whole !== 'cells' ||
      to.box.fromColumn !== to.box.toColumn ||
      to.box.fromRow !== to.box.toRow ||
      (to.sheet !== undefined && to.sheet.toLowerCase() !== sheet.name.toLowerCase()) ||
      to.box.fromRow !== box.fromRow)
  )
    return refuse('invalid', 'Choose a cell on the same sheet and starting row')
  const start = to?.box?.fromColumn ?? box.fromColumn
  const fields: Field[] = []
  for (let row = box.fromRow; row <= box.toRow; row++) {
    const r = sheet.rows.keyAt(row),
      at = columnLetters(box.fromColumn) + row
    if (r === undefined) return refuse('deleted', 'The source row is gone')
    const cell = sheet.cell(r, source),
      value = cell?.typed ?? ''
    if (typeof value !== 'string' || cell?.formula !== undefined || cell?.spilledFrom !== undefined)
      return refuse('invalid', 'Split plain text only. Check ' + at)
    const line = parse(value, delimiter, quote, at)
    if (isRefusal(line)) return line
    if (fields.length + line.length > mostFields) return refuse('invalid', 'Split at most 10,000 fields at once')
    for (const [i, text] of line.entries()) {
      const column = start + i,
        c = sheet.columns.keyAt(column)
      if (c === undefined) return refuse('invalid', 'The fields extend beyond the last column')
      const current = sheet.cell(r, c)
      const collision =
        (c !== source || i !== 0) &&
        current !== undefined &&
        (current.typed !== null || current.formula !== undefined || current.spilledFrom !== undefined)
      fields.push({ row, column, r, c, text, collision })
    }
  }
  return { sheet, source, fields }
}
