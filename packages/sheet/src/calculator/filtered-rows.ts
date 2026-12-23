import { effectiveColours } from './effective-colours.ts'
import { formatNumber } from '@office/draw'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { TableId } from '../model/ids.ts'
import type { Filter } from '../model/sheet-parts.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

const shownText = (book: WorkbookReader, cell: Cell | undefined): string => {
  const value = shownValue(cell)
  return value === null || cell === undefined
    ? ''
    : typeof value === 'object'
      ? value.error
      : formatNumber(value, book.style(cell.style).numberFormat, { date1904: book.calculation.date1904 }).text
}
type Column = Filter['columns'][number]
const pattern = (text: string): RegExp =>
  new RegExp(
    `^${text.replace(/~([*?~])|([*?])|([.+^${}()|[\]\\])/g, (_all, plain: string | undefined, wild: string | undefined, odd: string | undefined) => (plain !== undefined ? `\\${plain}` : wild === '*' ? '.*' : wild === '?' ? '.' : `\\${odd ?? ''}`))}$`,
    'is',
  )
function holds({ compare, value }: NonNullable<Column['conditions']>[number], shown: string, cell: Scalar): boolean {
  const number = value.trim() === '' ? Number.NaN : Number(value)
  if (Number.isNaN(number)) {
    if (compare === 'equal' || compare === 'notEqual')
      return (value === '' ? shown === '' : pattern(value).test(shown)) === (compare === 'equal')
    if (typeof cell !== 'string') return false
    const order = cell.toLowerCase() === value.toLowerCase() ? 0 : cell.toLowerCase() < value.toLowerCase() ? -1 : 1
    return compare === 'greaterThan'
      ? order > 0
      : compare === 'greaterThanOrEqual'
        ? order >= 0
        : compare === 'lessThan'
          ? order < 0
          : order <= 0
  }
  if (typeof cell !== 'number') return compare === 'notEqual'
  switch (compare) {
    case 'equal':
      return cell === number
    case 'notEqual':
      return cell !== number
    case 'greaterThan':
      return cell > number
    case 'greaterThanOrEqual':
      return cell >= number
    case 'lessThan':
      return cell < number
    case 'lessThanOrEqual':
      return cell <= number
  }
}
export interface Filtering {
  readonly table?: TableId | undefined
  readonly data: Box
  readonly columns: readonly Column[]
}
export const filtersOn = (sheet: SheetReader): readonly Filtering[] => {
  const own = sheet.parts.filter,
    box = own === null ? undefined : boxIn(sheet, own.area)
  return [
    ...(own === null || box === undefined
      ? []
      : [{ data: { ...box, fromRow: box.fromRow + 1 }, columns: own.columns }]),
    ...tableBoxes(sheet).flatMap(({ table, box: whole, firstData, lastData }) =>
      table.filter === undefined
        ? []
        : [{ table: table.id, data: { ...whole, fromRow: firstData, toRow: lastData }, columns: table.filter.columns }],
    ),
  ]
}
const says = (c: Column): boolean =>
  c.fill !== undefined ||
  c.font !== undefined ||
  c.values !== undefined ||
  c.blanks === true ||
  c.conditions !== undefined ||
  c.top !== undefined
const onlyExcelKnows = (c: Column): boolean =>
  c.kept !== undefined &&
  c.fill === undefined &&
  c.font === undefined &&
  (/<(dateGroupItem|colorFilter|iconFilter|dynamicFilter)\b/.test(c.kept) ||
    (c.top === undefined && /<top10\b/.test(c.kept)))
export function hides(
  book: WorkbookReader,
  sheet: SheetReader,
  { data, columns }: Filtering,
): (row: number) => boolean {
  const active = columns.filter((c) => says(c) || onlyExcelKnows(c)),
    inside = (row: number): boolean => row >= data.fromRow && row <= data.toRow
  if (active.length === 0) return () => false
  if (active.some(onlyExcelKnows)) return inside
  const tests = active.map((c) => fitting(book, sheet, data, c))
  return (row) => inside(row) && !tests.every((test) => test(row))
}
function fitting(book: WorkbookReader, sheet: SheetReader, box: Box, c: Column): (row: number) => boolean {
  const cell = (row: number): Cell | undefined => {
    const key = sheet.rows.keyAt(row)
    return key === undefined ? undefined : sheet.cell(key, c.column)
  }
  const colour = c.fill ?? c.font
  if (colour !== undefined) {
    const visible = effectiveColours(book, sheet)
    return (row) => {
      const key = sheet.rows.keyAt(row)
      return (
        key !== undefined &&
        visible(key, c.column, c.fill === undefined ? 'font' : 'fill')?.toUpperCase() === colour.toUpperCase()
      )
    }
  }
  if (c.top !== undefined) {
    const numbers: number[] = []
    for (let r = box.fromRow; r <= Math.min(box.toRow, sheet.used.rows); r++) {
      const value = shownValue(cell(r))
      if (typeof value === 'number') numbers.push(value)
    }
    const edge = numbers.sort((a, b) => b - a)[Math.min(c.top, numbers.length) - 1] ?? Number.POSITIVE_INFINITY
    return (row) => {
      const value = shownValue(cell(row))
      return typeof value === 'number' && value >= edge
    }
  }
  if (c.conditions !== undefined) {
    const list = c.conditions
    return (row) => {
      const here = cell(row),
        test = (x: (typeof list)[number]): boolean => holds(x, shownText(book, here), shownValue(here))
      return c.both === true ? list.every(test) : list.some(test)
    }
  }
  const values = new Set((c.values ?? []).map((v) => v.trim().toLowerCase())),
    numbers = new Set((c.values ?? []).map(Number).filter((n) => !Number.isNaN(n)))
  return (row) => {
    const here = cell(row),
      text = shownText(book, here).trim(),
      value = shownValue(here)
    return text === ''
      ? c.blanks === true
      : values.has(text.toLowerCase()) || (typeof value === 'number' && numbers.has(value))
  }
}
