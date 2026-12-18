import { isRefusal, listOf, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { functionNames } from '../calculator/function-list.ts'
import { tokensOf } from '../calculator/formula-tree.ts'
import { storeFormula } from '../calculator/formula-text.ts'
import type { Formula } from '../model/cell.ts'
import { ColumnKey, RowKey, mostColumns, mostRows, type SheetId } from '../model/ids.ts'
import type { Made, SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { CellValue } from './inputs.ts'
import { lastingScalar } from './lasting.ts'
import { Content } from './step.ts'
import { said } from './values.ts'
import { asSeen } from './view.ts'
import { formulaFrom, type Own } from './where.ts'

export const Write = record({ row: RowKey, column: ColumnKey, content: Content, look: z.enum(['date', 'dateTime', 'time', 'text']).optional() })
export type Write = z.infer<typeof Write>
export const Writes = listOf(Write)

export function whyNotCalculated(book: WorkbookReader, formula: Formula): string | undefined {
  const tokens = tokensOf(formula), known = new Set([...functionNames(), 'SINGLE', 'ANCHORARRAY']), own = new Set<string>()
  for (const t of tokens) if (t.kind === 'word' && !t.called) own.add(t.text.toUpperCase())
  for (const t of tokens) {
    if (t.kind !== 'word' || !t.called) continue
    const name = t.text.toUpperCase()
    if (!known.has(name) && !own.has(name) && !book.names.some((n) => n.name.toUpperCase() === name)) return t.text
  }
  return undefined
}
export const cannotCalculate = (book: WorkbookReader, formula: Formula): Refusal<'unsupported'> | undefined => {
  const name = whyNotCalculated(book, formula)
  return name === undefined ? undefined : refuse('unsupported', `We cannot calculate ${name} yet, so a formula with it is not written. Use other functions, or type the number`)
}

export interface Grid {
  readonly sheet: SheetId
  readonly rows: readonly (RowKey | undefined)[]
  readonly columns: readonly (ColumnKey | undefined)[]
  readonly own?: Own | undefined
  readonly made?: readonly Made[] | undefined
}
export function writesFrom(book: WorkbookReader, values: readonly (readonly CellValue[])[], { sheet, rows, columns, own, made }: Grid): readonly Write[] | Refusal<'invalid' | 'deleted' | 'unsupported'> {
  const seen = asSeen(book, made), writes: Write[] = []
  for (const [r, line] of values.entries()) for (const [c, value] of line.entries()) {
    const row = rows[r], column = columns[c], what = said(value, book.calculation.date1904)
    if (row === undefined || column === undefined) return refuse('invalid', `These values do not fit. A sheet ends at row ${mostRows} and at column ${mostColumns}`)
    if (isRefusal(what)) return what
    if (what.kind === 'skip') continue
    if (what.kind === 'clear') { writes.push({ row, column, content: {} }); continue }
    if (what.kind === 'value') { writes.push({ row, column, content: { typed: lastingScalar(what.value) }, ...(what.look === undefined ? {} : { look: what.look }) }); continue }
    const formula = formulaFrom(book, what.text, { sheet, row, column, own, seen }), wrong = isRefusal(formula) ? formula : cannotCalculate(book, formula)
    if (wrong !== undefined) return wrong
    if (!isRefusal(formula)) writes.push({ row, column, content: { formula: storeFormula(formula) } })
  }
  return writes
}
export const keysDown = (sheet: SheetReader, from: number, count: number): readonly (RowKey | undefined)[] => Array.from({ length: count }, (_, i) => sheet.rows.keyAt(from + i))
export const keysAcross = (sheet: SheetReader, from: number, count: number): readonly (ColumnKey | undefined)[] => Array.from({ length: count }, (_, i) => sheet.columns.keyAt(from + i))
export const widthOf = (values: readonly (readonly unknown[])[]): number => values.reduce((most, line) => Math.max(most, line.length), 0)
export function filledNow(sheet: SheetReader, writes: readonly { readonly row: RowKey; readonly column: ColumnKey }[]): ReadonlySet<string> {
  return new Set(writes.flatMap(({ row, column }) => {
    const cell = sheet.cell(row, column)
    return cell === undefined || cell.typed === null && cell.formula === undefined && cell.spilledFrom === undefined ? [] : [`${sheet.rows.positionOf(row) ?? 0}/${sheet.columns.positionOf(column) ?? 0}`]
  }))
}
