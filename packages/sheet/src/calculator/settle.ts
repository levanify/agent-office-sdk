import { z } from 'zod'
import { Amount, type SettleContext, type Settled } from '@office/core'
import { Area, Scalar, type Result } from '../model/cell.ts'
import { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { calculatorOf, type MovedResult, type PlacedCell, type Spilled } from './calculate.ts'

const Letter = z.enum(['c', 's', 'm', 'o', 'x', '-', '?'])
const RecordedCell = z.union([z.tuple([RowKey, ColumnKey, Letter]), z.tuple([RowKey, ColumnKey, Letter, Scalar])])
const RecordedSpill = z.strictObject({ row: RowKey, column: ColumnKey, from: z.strictObject({ row: RowKey, column: ColumnKey }).optional(), area: Area.optional() })
export const RecordedResults = z.strictObject({ random: Amount.optional(), sheets: z.array(z.strictObject({ sheet: SheetId, cells: z.array(RecordedCell), spills: z.array(RecordedSpill).optional() })) })
type RecordedCell = z.infer<typeof RecordedCell>
type RecordedSpill = z.infer<typeof RecordedSpill>
interface RecordedSheet { readonly sheet: SheetId; readonly cells: readonly RecordedCell[]; readonly spills?: readonly RecordedSpill[] }

function written(row: RowKey, column: ColumnKey, result: Result | undefined): RecordedCell {
  switch (result?.state) {
    case undefined: return [row, column, '-']
    case 'missing': return [row, column, 'x']
    case 'calculated': return [row, column, 'c', scalar(result.value)]
    case 'saved': return [row, column, 's', scalar(result.value)]
    case 'may_be_old': return [row, column, 'm', scalar(result.lastKnown)]
    case 'out_of_date': return [row, column, 'o', scalar(result.lastKnown)]
  }
}
const scalar = (value: z.input<typeof Scalar>): z.infer<typeof Scalar> => typeof value === 'number' ? Amount.parse(value) : Scalar.parse(value)
function readBack([, , letter, value = null]: RecordedCell): Result | undefined {
  switch (letter) {
    case '-': case '?': return undefined
    case 'x': return { state: 'missing' }
    case 'c': return { state: 'calculated', value }
    case 's': return { state: 'saved', value }
    case 'm': return { state: 'may_be_old', lastKnown: value }
    case 'o': return { state: 'out_of_date', lastKnown: value }
  }
}
const keyOf = ({ sheet, row, column }: PlacedCell): string => `${sheet}/${row}/${column}`
function recorded(moved: readonly MovedResult[], which: 'before' | 'after', typed: ReadonlySet<string>): readonly RecordedSheet[] {
  const cellOf = (m: MovedResult): RecordedCell => which === 'before' && (m.before === undefined || m.before.state === 'missing') && typed.has(keyOf(m)) ? [m.row, m.column, '?'] : written(m.row, m.column, m[which])
  return [...new Set(moved.map((m) => m.sheet))].map((sheet) => {
    const here = moved.filter((m) => m.sheet === sheet), spills = here.flatMap(({ row, column, spill }) => spill === undefined ? [] : [spilled(row, column, spill[which])])
    return { sheet, cells: here.map(cellOf), ...(spills.length === 0 ? {} : { spills }) }
  })
}
const spilled = (row: RowKey, column: ColumnKey, { from, area }: Spilled): RecordedSpill => ({ row, column, ...(from === undefined ? {} : { from }), ...(area === undefined ? {} : { area }) })

export function settleWorkbook(book: Workbook, { now, fresh }: SettleContext): Settled | undefined {
  const calculator = calculatorOf(book)
  if (calculator === undefined) throw new Error('This workbook is not being calculated. Call startCalculating when it opens, before the first edit')
  const seed = book.calculation.random, touched = book.takeTouched(), typed = new Set(touched.cells.map(keyOf)), moved = calculator.recalculate({ touched, now, fresh }), drawn = book.calculation.random
  if (moved.length === 0 && seed === drawn) return undefined
  const random = (n: Amount): { readonly random?: Amount } => seed === drawn ? {} : { random: n }
  return { after: { ...random(drawn), sheets: recorded(moved, 'after', typed) }, before: { ...random(seed), sheets: recorded(moved, 'before', typed) }, count: moved.length }
}
export function putResults(book: Workbook, results: unknown): void {
  const { random, sheets } = RecordedResults.parse(results), places: PlacedCell[] = [], unsure: PlacedCell[] = []
  if (random !== undefined) book.putCalculation({ ...book.calculation, random })
  let anySpills = false
  for (const { sheet, cells, spills } of sheets) {
    const placed = new Map((spills ?? []).map((s) => [`${s.row}/${s.column}`, s]))
    anySpills ||= placed.size > 0
    for (const cell of cells) {
      const [row, column] = cell, spill = placed.get(`${row}/${column}`), result = readBack(cell)
      places.push({ sheet, row, column })
      if (cell[2] === '?') { unsure.push({ sheet, row, column }); if (spill !== undefined) book.putSpillArea(sheet, row, column, spill.area); continue }
      if (spill !== undefined && book.sheet(sheet)?.cell(row, column)?.formula === undefined) book.putSpill(sheet, row, column, spill.from, result)
      else { book.putResult(sheet, row, column, result); if (spill !== undefined) book.putSpillArea(sheet, row, column, spill.area) }
    }
  }
  calculatorOf(book)?.fallBehind(book.takeTouched(), places, unsure, anySpills)
}
