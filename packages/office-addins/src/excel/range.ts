import type { NativeObject } from './ownership.ts'
import type { Shapes } from './shapes.ts'
import type { NativeType } from '../model/native-chart.ts'
import { fieldsOf } from '../model/fields.ts'
import { frozen, isRefusal, refuse, type Refusal } from '@office/core'
import type { Rectangle, Value, Cell } from '../model/selection.ts'
import { z } from 'zod'

type Loadable = { readonly load: (fields: string) => void }
export interface SelectedRange extends Loadable {
  readonly getTables?: (fullyContained: boolean) => Loadable & {
    readonly items: readonly { readonly getRange: () => SelectedRange }[]
  }
  readonly worksheet: Loadable & {
    readonly id: unknown
    readonly name: unknown
    readonly shapes?: Shapes
    readonly charts?: {
      readonly load?: (properties: string) => void
      readonly items?: readonly NativeObject[]
      readonly add: (type: NativeType, source: SelectedRange, by: 'Auto' | 'Columns') => Loadable & { readonly name: unknown; readonly chartType: unknown }
    }
  }
  readonly address: unknown
  readonly rowCount: unknown
  readonly columnCount: unknown
  readonly rowIndex: unknown
  readonly columnIndex: unknown
  readonly values: unknown
  readonly text: unknown
  readonly formulas: unknown
  readonly valueTypes: unknown
  readonly numberFormat: unknown
  readonly getRow: (index: number) => Loadable & { readonly rowHidden: unknown }
  readonly getColumn: (index: number) => Loadable & { readonly columnHidden: unknown }
}

function valueOf(type: string | undefined, raw: unknown): Value | undefined {
  switch (type) {
    case undefined: return undefined
    case 'Double': case 'Integer': return typeof raw === 'number' && Number.isFinite(raw) ? { kind: 'number', value: raw } : undefined
    case 'String': case 'Error': return typeof raw === 'string' ? { kind: type === 'Error' ? 'error' : 'text', value: raw } : undefined
    case 'Boolean': return typeof raw === 'boolean' ? { kind: 'boolean', value: raw } : undefined
    case 'Empty': return raw === '' || raw === null ? { kind: 'empty', value: null } : undefined
    default: return undefined
  }
}

export async function readRange(range: SelectedRange, sync: () => Promise<unknown>): Promise<Rectangle | Refusal> {
  const sheet = range.worksheet
  const locate = () => {
    range.load('address,rowIndex,columnIndex,rowCount,columnCount')
    sheet.load('id,name')
  }
  locate()
  const bounds = await sync()
  if (isRefusal(bounds)) return bounds
  const dimensions = z.object({
    rowCount: z.int().positive(), columnCount: z.int().positive(), rowIndex: z.int().nonnegative(), columnIndex: z.int().nonnegative(),
    address: z.string().min(1),
  }).safeParse(range)
  const invalid = refuse('invalid', 'Select one complete rectangle in a worksheet.')
  if (!dimensions.success || typeof sheet.id !== 'string' || sheet.id === '' || typeof sheet.name !== 'string' || sheet.name === '') return invalid
  const { rowCount, columnCount, rowIndex, columnIndex, address } = dimensions.data
  const sheetId = sheet.id, sheetName = sheet.name
  if (rowIndex + rowCount > 1048576 || columnIndex + columnCount > 16384) return invalid
  if (rowCount * columnCount > 10000) return refuse('unsupported', 'Select at most 10,000 cells.')
  if (typeof range.getRow !== 'function' || typeof range.getColumn !== 'function') return refuse('unsupported', 'Excel cannot inspect hidden cells.')
  const rows = Array.from({ length: rowCount }, (_, i) => range.getRow(i))
  const columns = Array.from({ length: columnCount }, (_, i) => range.getColumn(i))
  for (const row of rows) row.load('rowHidden')
  for (const column of columns) column.load('columnHidden')
  locate()
  range.load('values,text,numberFormat,formulas,valueTypes')
  const contents = await sync()
  if (isRefusal(contents)) return contents
  if (sheet.id !== sheetId || sheet.name !== sheetName || range.address !== address || range.rowIndex !== rowIndex
    || range.columnIndex !== columnIndex || range.rowCount !== rowCount || range.columnCount !== columnCount) {
    return refuse('changed_since', 'The worksheet or range changed during the read. Review it again.')
  }
  const matrix = <T>(item: z.ZodType<T>) => z.array(z.array(item).length(columnCount)).length(rowCount)
  const scalar = z.union([z.string(), z.number(), z.boolean(), z.null()])
  const data = z.object({
    values: matrix(scalar), formulas: matrix(scalar), valueTypes: matrix(z.string()), text: matrix(z.string()), numberFormat: matrix(z.string()),
  }).safeParse(range)
  const hiddenRows = z.array(z.boolean()).safeParse(rows.map((row) => row.rowHidden))
  const hiddenColumns = z.array(z.boolean()).safeParse(columns.map((column) => column.columnHidden))
  if (!data.success || !hiddenRows.success || !hiddenColumns.success) return invalid
  const { values, formulas, valueTypes, text, numberFormat } = data.data
  const cells: Cell[][] = []
  for (const [r, line] of values.entries()) {
    const result: Cell[] = []
    for (const [c, raw] of line.entries()) {
      const value = valueOf(valueTypes[r]?.[c], raw), expression = formulas[r]?.[c], shown = text[r]?.[c]
      if (value === undefined || shown === undefined) return invalid
      const formula = typeof expression === 'string' && expression.startsWith('=') && expression !== raw ? expression : undefined
      result.push({ ...value, formula, text: shown, format: numberFormat[r]?.[c] })
    }
    cells.push(result)
  }
  return frozen({ sheetId, sheetName, address, row: rowIndex, column: columnIndex, dateSystem: 'unknown',
    fields: fieldsOf(cells), rows: cells, shown: text, hiddenRows: hiddenRows.data, hiddenColumns: hiddenColumns.data })
}

const tableText = z.string().min(1).max(255).refine((value) => value === value.trim())
const table = z.object({
  id: tableText, name: tableText, showHeaders: z.boolean(), showTotals: z.boolean(),
})

export async function tableAt(selection: SelectedRange, sync: () => Promise<unknown>) {
  const missing = refuse('unsupported', 'Read a plain selection. Whole tables require ExcelApi 1.9.')
  if (typeof selection.getTables !== 'function') return missing
  const tables = selection.getTables(false)
  const load = async () => {
    tables.load('items/id,items/name,items/showHeaders,items/showTotals')
    await sync()
  }
  await load()
  const match = tables.items[0]
  if (!match || tables.items.length !== 1) return refuse('invalid', 'Select cells in exactly one table.')
  const parsed = table.safeParse(match)
  if (!parsed.success) return refuse('invalid', 'Excel could not confirm the table identity.')
  const { id, name, showHeaders, showTotals } = parsed.data
  if (!showHeaders || showTotals) return refuse('unsupported', 'Select a plain range with headers and without the totals row.')
  if (typeof match.getRange !== 'function') return missing
  const verify = async () => {
    await load()
    const now = table.safeParse(tables.items[0])
    if (tables.items.length !== 1 || !now.success || now.data.id !== id || now.data.name !== name || !now.data.showHeaders || now.data.showTotals) {
      return refuse('changed_since', 'The table changed during the read. Review it again.')
    }
    return undefined
  }
  return { range: match.getRange(), identity: { table: { id, name } }, verify }
}

export const rangeRequired = () => refuse('unsupported', 'Read the exact range directly for a saved binding or managed worksheet drawing.')
