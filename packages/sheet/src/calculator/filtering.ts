import { isRefusal, refuse, type Refusal } from '@office/core'
import { filterView, type FilterAsk, type FilterView } from '@office/core'
import { areaIn } from '../model/boxes.ts'
import { Filter } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { hides } from './filtered-rows.ts'
import { columnLetters, columnPosition, type Box } from '../model/address.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { headingText } from './heading-text.ts'

export function columnSaid(sheet: SheetReader, box: Box, said: string, headings: boolean): ColumnKey | Refusal<'invalid'> {
  const row = headings ? sheet.rows.keyAt(box.fromRow) : undefined
  for (let c = box.fromColumn; c <= box.toColumn && row !== undefined; c++) { const column = sheet.columns.keyAt(c); if (column !== undefined && headingText(sheet.cell(row, column)).toLowerCase() === said.trim().toLowerCase()) return column }
  const at = /^[A-Za-z]{1,3}$/.test(said) ? columnPosition(said.toUpperCase()) : 0, column = at >= box.fromColumn && at <= box.toColumn ? sheet.columns.keyAt(at) : undefined
  return column ?? refuse('invalid', `There is no column "${said}" here. Use a heading, or a letter from ${columnLetters(box.fromColumn)} to ${columnLetters(box.toColumn)}`)
}
export function columnsFrom(sheet: SheetReader, box: Box, asked: readonly FilterAsk[]): readonly unknown[] | Refusal<'invalid'> {
  const columns: unknown[] = []
  for (const { column: said, values, blanks, conditions, both, top, fill, font } of asked) {
    const column = columnSaid(sheet, box, said, true)
    if (isRefusal(column)) return column
    if ([values ?? (blanks === true ? blanks : undefined), conditions, top, fill, font].filter((x) => x !== undefined).length !== 1) return refuse('invalid', `For "${said}", choose values, conditions, top, fill or font`)
    columns.push({ column, ...fill === undefined ? {} : { fill: fill.toUpperCase() }, ...font === undefined ? {} : { font: font.toUpperCase() }, ...(values === undefined && blanks !== true ? {} : { values: (values ?? []).map(String), ...(blanks === true ? { blanks } : {}) }), ...(conditions === undefined ? {} : { conditions: conditions.map((c) => ({ compare: c.is, value: String(c.value) })) }), ...(both === true ? { both } : {}), ...(top === undefined ? {} : { top }) })
  }
  return columns
}

export function privateRows(book: WorkbookReader, sheet: SheetReader, box: Box, options: FilterView): readonly number[] | Refusal<'invalid'> {
  const selected = filterView.safeParse(options)
  if (!selected.success) return refuse('invalid', 'Give the view a name and one or more filters')
  const count = box.toRow - box.fromRow
  if (count < 1 || count > 100_000 || count * selected.data.columns.length > 500_000) return refuse('invalid', 'Choose a header and up to 100,000 data rows, with at most 500,000 comparisons')
  const columns = columnsFrom(sheet, box, selected.data.columns)
  if (isRefusal(columns)) return columns
  const filter = Filter.safeParse({ area: areaIn(sheet, box), columns })
  if (!filter.success) return refuse('invalid', 'Check the filter columns and values')
  const hidden = hides(book, sheet, { data: { ...box, fromRow: box.fromRow + 1 }, columns: filter.data.columns })
  const visible: number[] = []
  for (let row = box.fromRow + 1; row <= box.toRow; row++) {
    const key = sheet.rows.keyAt(row)
    if (key !== undefined && sheet.rowSizes.get(key)?.hidden !== true && !hidden(row)) visible.push(row)
  }
  return visible
}
