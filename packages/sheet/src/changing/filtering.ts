import { formatNumber } from '@office/draw'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { columnLetters, columnPosition, type Box } from '../model/address.ts'
import { shownValue, type Cell, type Scalar } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { Filter } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { headingText } from './put-writes.ts'

const compares = ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual'] as const
export const FilterAsk = z.strictObject({
  column: z.string().min(1).max(300).describe('The heading of the column, or its letter'), values: z.array(z.union([z.string(), z.number()])).max(10_000).optional().describe('Show only these, as the cells show them'), blanks: z.boolean().optional().describe('Show empty cells too'),
  conditions: z.array(z.strictObject({ is: z.enum(compares), value: z.union([z.string(), z.number()]).describe('In text, * stands for any letters and ? for one') })).min(1).max(2).optional(), both: z.boolean().optional().describe('true when both conditions must hold'), top: z.int().min(1).max(500).optional().describe('Show only the largest numbers, such as 10'),
})
export type FilterAsk = z.infer<typeof FilterAsk>
export function columnSaid(sheet: SheetReader, box: Box, said: string, headings: boolean): ColumnKey | Refusal<'invalid'> {
  const row = headings ? sheet.rows.keyAt(box.fromRow) : undefined
  for (let c = box.fromColumn; c <= box.toColumn && row !== undefined; c++) { const column = sheet.columns.keyAt(c); if (column !== undefined && headingText(sheet.cell(row, column)).toLowerCase() === said.trim().toLowerCase()) return column }
  const at = /^[A-Za-z]{1,3}$/.test(said) ? columnPosition(said.toUpperCase()) : 0, column = at >= box.fromColumn && at <= box.toColumn ? sheet.columns.keyAt(at) : undefined
  return column ?? refuse('invalid', `There is no column "${said}" here. Use a heading, or a letter from ${columnLetters(box.fromColumn)} to ${columnLetters(box.toColumn)}`)
}
export const shownText = (book: WorkbookReader, cell: Cell | undefined): string => {
  const value = shownValue(cell)
  return value === null || cell === undefined ? '' : typeof value === 'object' ? value.error : formatNumber(value, book.style(cell.style).numberFormat, { date1904: book.calculation.date1904 }).text
}
export function columnsFrom(sheet: SheetReader, box: Box, asked: readonly FilterAsk[]): readonly unknown[] | Refusal<'invalid'> {
  const columns: unknown[] = []
  for (const { column: said, values, blanks, conditions, both, top } of asked) {
    const column = columnSaid(sheet, box, said, true)
    if (isRefusal(column)) return column
    if ([values ?? (blanks === true ? blanks : undefined), conditions, top].filter((x) => x !== undefined).length !== 1) return refuse('invalid', `For "${said}", give values, or conditions, or top`)
    columns.push({ column, ...(values === undefined && blanks !== true ? {} : { values: (values ?? []).map(String), ...(blanks === true ? { blanks } : {}) }), ...(conditions === undefined ? {} : { conditions: conditions.map((c) => ({ compare: c.is, value: String(c.value) })) }), ...(both === true ? { both } : {}), ...(top === undefined ? {} : { top }) })
  }
  return columns
}
type Column = Filter['columns'][number]
const pattern = (text: string): RegExp => new RegExp(`^${text.replace(/~([*?~])|([*?])|([.+^${}()|[\]\\])/g, (_all, plain: string | undefined, wild: string | undefined, odd: string | undefined) => (plain !== undefined ? `\\${plain}` : wild === '*' ? '.*' : wild === '?' ? '.' : `\\${odd ?? ''}`))}$`, 'is')
function holds({ compare, value }: NonNullable<Column['conditions']>[number], shown: string, cell: Scalar): boolean {
  const number = value.trim() === '' ? Number.NaN : Number(value)
  if (Number.isNaN(number)) {
    if (compare === 'equal' || compare === 'notEqual') return (value === '' ? shown === '' : pattern(value).test(shown)) === (compare === 'equal')
    if (typeof cell !== 'string') return false
    const order = cell.toLowerCase() === value.toLowerCase() ? 0 : cell.toLowerCase() < value.toLowerCase() ? -1 : 1
    return compare === 'greaterThan' ? order > 0 : compare === 'greaterThanOrEqual' ? order >= 0 : compare === 'lessThan' ? order < 0 : order <= 0
  }
  if (typeof cell !== 'number') return compare === 'notEqual'
  switch (compare) {
    case 'equal': return cell === number
    case 'notEqual': return cell !== number
    case 'greaterThan': return cell > number
    case 'greaterThanOrEqual': return cell >= number
    case 'lessThan': return cell < number
    case 'lessThanOrEqual': return cell <= number
  }
}
export function hiddenBy(book: WorkbookReader, sheet: SheetReader, box: Box, columns: readonly Column[]): readonly number[] {
  const tests = columns.map((c): ((row: number) => boolean) => {
    const cell = (row: number): Cell | undefined => { const key = sheet.rows.keyAt(row); return key === undefined ? undefined : sheet.cell(key, c.column) }
    if (c.top !== undefined) {
      const numbers: number[] = []
      for (let r = box.fromRow; r <= box.toRow; r++) { const value = shownValue(cell(r)); if (typeof value === 'number') numbers.push(value) }
      const edge = numbers.sort((a, b) => b - a)[Math.min(c.top, numbers.length) - 1] ?? Number.POSITIVE_INFINITY
      return (row) => { const value = shownValue(cell(row)); return typeof value === 'number' && value >= edge }
    }
    if (c.conditions !== undefined) { const list = c.conditions; return (row) => { const here = cell(row), test = (x: (typeof list)[number]): boolean => holds(x, shownText(book, here), shownValue(here)); return c.both === true ? list.every(test) : list.some(test) } }
    const values = new Set((c.values ?? []).map((v) => v.trim().toLowerCase())), numbers = new Set((c.values ?? []).map(Number).filter((n) => !Number.isNaN(n)))
    return (row) => { const here = cell(row), text = shownText(book, here).trim(), value = shownValue(here); return text === '' ? c.blanks === true : values.has(text.toLowerCase()) || typeof value === 'number' && numbers.has(value) }
  })
  const hidden: number[] = []
  for (let r = box.fromRow; r <= box.toRow; r++) if (!tests.every((test) => test(r))) hidden.push(r)
  return hidden
}
