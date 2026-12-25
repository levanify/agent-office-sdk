import { refuse, type Refusal } from '@office/core'
import { calendarOf } from '@office/draw'
import { shownValue } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import { key, type TableHere } from './pivot-group.ts'
import type { Pivot } from './sheet-parts.ts'

interface RowsChosen {
  readonly filter: Pivot['filter']
  readonly dates: Pivot['dateWindow']
  readonly keeps: (row: RowKey) => boolean | Refusal<'invalid' | 'unconfirmed'>
}
export function rowsChosen(
  { table, sheet }: TableHere,
  { filter, dateWindow: dates }: Pick<Pivot, 'filter' | 'dateWindow'>,
  date1904: boolean,
): RowsChosen | Refusal<'deleted'> {
  const known = (column: ColumnKey): boolean => table.columns.some((field) => field.column === column),
    included = new Set(filter?.members.map(key))
  if (dates !== undefined && !known(dates.column))
    return refuse('deleted', 'Choose a replacement for the removed date field')
  if (filter !== undefined && !known(filter.column))
    return refuse('deleted', 'Choose a replacement for the removed pivot filter field')
  const waits = (column: ColumnKey, row: RowKey): boolean => {
    const result = sheet.cell(row, column)?.result
    return result !== undefined && result.state !== 'calculated' && result.state !== 'saved'
  }
  const keeps = (row: RowKey): boolean | Refusal<'invalid' | 'unconfirmed'> => {
    if (filter !== undefined) {
      const value = shownValue(sheet.cell(row, filter.column))
      if (waits(filter.column, row))
        return refuse('unconfirmed', 'Recalculate the pivot filter field before refreshing')
      if ((typeof value === 'object' && value !== null) || !included.has(key(value))) return false
    }
    if (dates === undefined) return true
    const serial = shownValue(sheet.cell(row, dates.column))
    if (waits(dates.column, row)) return refuse('unconfirmed', 'Recalculate the date field before refreshing')
    if (serial === null) return false
    if (typeof serial !== 'number' || serial < 0 || serial >= 2_958_466)
      return refuse('invalid', 'The date field must contain only Excel dates or blanks')
    const { year, month, day } = calendarOf(serial, date1904)
    if (year > 9999) return refuse('invalid', 'The date field contains a value after the last Excel date')
    const iso = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
    return iso >= dates.from && iso <= dates.through
  }
  return { filter, dates, keeps }
}
