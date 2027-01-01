import { Result } from 'effect'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { filterView, type FilterAsk, type FilterView } from '@office/core'
import { areaIn } from '../model/boxes.ts'
import { Filter } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { hides } from './filtered-rows.ts'
import { columnLetters, columnPosition, type Box } from '../model/address.ts'
import { shownValue } from '../model/cell.ts'
import type { ColumnKey, RowKey } from '../model/ids.ts'
import { momentIn } from '../values/typed-number.ts'
import type { SheetReader } from '../model/workbook.ts'
import { headingText } from './heading-text.ts'

export function columnSaid(
  sheet: SheetReader,
  box: Box,
  said: string,
  headings: boolean,
): ColumnKey | Refusal<'invalid'> {
  const row = headings ? sheet.rows.keyAt(box.fromRow) : undefined
  for (let c = box.fromColumn; c <= box.toColumn && row !== undefined; c++) {
    const column = sheet.columns.keyAt(c)
    if (column !== undefined && headingText(sheet.cell(row, column)).trim().toLowerCase() === said.trim().toLowerCase())
      return column
  }
  const at = /^[A-Za-z]{1,3}$/.test(said) ? columnPosition(said.toUpperCase()) : 0,
    column = at >= box.fromColumn && at <= box.toColumn ? sheet.columns.keyAt(at) : undefined
  return (
    column ??
    refuse(
      'invalid',
      `There is no column "${said}" here. Use a heading, or a letter from ${columnLetters(box.fromColumn)} to ${columnLetters(box.toColumn)}`,
    )
  )
}
export const comparesOrder = (is: string): boolean => /^(greater|less)Than/.test(is)
export function firstNumber(sheet: SheetReader, box: Box, column: ColumnKey): RowKey | undefined {
  for (let at = box.fromRow + 1; at <= Math.min(box.toRow, sheet.used.rows); at++) {
    const row = sheet.rows.keyAt(at),
      value = row === undefined ? null : shownValue(sheet.cell(row, column))
    if (value !== null && typeof value !== 'object') return typeof value === 'number' ? row : undefined
  }
  return undefined
}
export function columnsFrom(
  book: WorkbookReader,
  sheet: SheetReader,
  box: Box,
  asked: readonly FilterAsk[],
): readonly unknown[] | Refusal<'invalid'> {
  const columns: unknown[] = []
  for (const { column: said, values, blanks, conditions, both, top, fill, font } of asked) {
    const column = columnSaid(sheet, box, said, true)
    if (isRefusal(column)) return column
    if (
      [values ?? (blanks === true ? blanks : undefined), conditions, top, fill, font].filter((x) => x !== undefined)
        .length !== 1
    )
      return refuse('invalid', `For "${said}", choose values, conditions, top, fill or font`)
    const { date1904 } = book.calculation,
      dated =
        conditions?.some((c) => comparesOrder(c.is) && typeof c.value === 'string') === true &&
        firstNumber(sheet, box, column) !== undefined
    columns.push({
      column,
      ...(fill === undefined ? {} : { fill: fill.toUpperCase() }),
      ...(font === undefined ? {} : { font: font.toUpperCase() }),
      ...(values === undefined && blanks !== true
        ? {}
        : { values: (values ?? []).map(String), ...(blanks === true ? { blanks } : {}) }),
      ...(conditions === undefined
        ? {}
        : {
            conditions: conditions.map((c) => ({
              compare: c.is,
              value: String(
                dated && comparesOrder(c.is) && typeof c.value === 'string'
                  ? (momentIn(c.value.trim(), { date1904 }) ?? c.value)
                  : c.value,
              ),
            })),
          }),
      ...(both === true ? { both } : {}),
      ...(top === undefined ? {} : { top }),
    })
  }
  return columns
}

export function privateRows(
  book: WorkbookReader,
  sheet: SheetReader,
  box: Box,
  options: FilterView,
): readonly number[] | Refusal<'invalid'> {
  const selected = readAs(filterView, options)
  if (Result.isFailure(selected)) return refuse('invalid', 'Give the view a name and one or more filters')
  const count = box.toRow - box.fromRow
  if (count < 1 || count > 100_000 || count * selected.success.columns.length > 500_000)
    return refuse('invalid', 'Choose a header and up to 100,000 data rows, with at most 500,000 comparisons')
  const columns = columnsFrom(book, sheet, box, selected.success.columns)
  if (isRefusal(columns)) return columns
  const filter = readAs(Filter, { area: areaIn(sheet, box), columns })
  if (Result.isFailure(filter)) return refuse('invalid', 'Check the filter columns and values')
  const hidden = hides(book, sheet, { data: { ...box, fromRow: box.fromRow + 1 }, columns: filter.success.columns })
  const visible: number[] = []
  for (let row = box.fromRow + 1; row <= box.toRow; row++) {
    const key = sheet.rows.keyAt(row)
    if (key !== undefined && sheet.rowSizes.get(key)?.hidden !== true && !hidden(row)) visible.push(row)
  }
  return visible
}
