import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { columnLetters, columnPosition, type Box } from '../model/address.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { headingText } from './heading-names.ts'

const compares = ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual'] as const
const colour = z.string().regex(/^#[0-9a-fA-F]{6}$/).optional()
export const FilterAsk = z.strictObject({
  fill: colour, font: colour,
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
