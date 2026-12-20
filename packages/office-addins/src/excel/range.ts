import { frozen, refuse, type Refusal } from '@office/core'
import type { ShownCell } from '@office/draw'
import type { ValueAt } from '@office/sheet'
import { z } from 'zod'

export interface Selection {
  readonly sheetId: string
  readonly sheetName: string
  readonly address: string
  readonly row: number
  readonly column: number
  readonly dateSystem: 'unknown'
  readonly rows: readonly (readonly Cell[])[]
  readonly shown: ValueAt['shown']
  readonly hiddenRows: readonly boolean[]
  readonly hiddenColumns: readonly boolean[]
}
type Value = { readonly kind: 'number'; readonly value: number } | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'empty'; readonly value: null } | { readonly kind: 'text' | 'error'; readonly value: string }
type Cell = Value & Pick<ShownCell, 'formula' | 'format'> & { readonly text: string }
type Loadable = { load(fields: string): void }
export interface SelectedRange extends Loadable {
  readonly worksheet: Loadable & {
    readonly id: unknown
    readonly name: unknown
    readonly charts?: { add(type: 'ColumnClustered', source: SelectedRange, by: 'Auto'): Loadable & { name: unknown; chartType: unknown } }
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
  getRow(index: number): Loadable & { rowHidden: unknown }
  getColumn(index: number): Loadable & { columnHidden: unknown }
}

function valueOf(type: string | undefined, raw: unknown): Value | undefined {
  switch (type) {
    case 'Double': case 'Integer': return typeof raw === 'number' && Number.isFinite(raw) ? { kind: 'number', value: raw } : undefined
    case 'String': case 'Error': return typeof raw === 'string' ? { kind: type === 'Error' ? 'error' : 'text', value: raw } : undefined
    case 'Boolean': return typeof raw === 'boolean' ? { kind: 'boolean', value: raw } : undefined
    case 'Empty': return raw === '' || raw === null ? { kind: 'empty', value: null } : undefined
    default: return undefined
  }
}

export async function readRange(range: SelectedRange, sync: () => Promise<unknown>): Promise<Selection | Refusal> {
  const sheet = range.worksheet
  range.load('address,rowIndex,columnIndex,rowCount,columnCount')
  sheet.load('id,name')
  await sync()
  const dimensions = z.object({
    rowCount: z.int().positive(), columnCount: z.int().positive(), rowIndex: z.int().nonnegative(), columnIndex: z.int().nonnegative(),
    address: z.string().min(1),
  }).safeParse(range)
  const invalid = refuse('invalid', 'Select one complete rectangle in a worksheet.')
  if (!dimensions.success || typeof sheet.id !== 'string' || !sheet.id || typeof sheet.name !== 'string' || !sheet.name) return invalid
  const { rowCount, columnCount, rowIndex, columnIndex, address } = dimensions.data
  if (rowIndex + rowCount > 1048576 || columnIndex + columnCount > 16384) return invalid
  if (rowCount * columnCount > 10000) return refuse('unsupported', 'Select at most 10,000 cells.')
  if (typeof range.getRow !== 'function' || typeof range.getColumn !== 'function') return refuse('unsupported', 'Excel cannot inspect hidden cells.')
  const rows = Array.from({ length: rowCount }, (_, i) => range.getRow(i))
  const columns = Array.from({ length: columnCount }, (_, i) => range.getColumn(i))
  for (const row of rows) row.load('rowHidden')
  for (const column of columns) column.load('columnHidden')
  range.load('values,text,numberFormat,formulas,valueTypes')
  await sync()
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
  return frozen({ sheetId: sheet.id, sheetName: sheet.name, address, row: rowIndex, column: columnIndex, dateSystem: 'unknown',
    rows: cells, shown: text, hiddenRows: hiddenRows.data, hiddenColumns: hiddenColumns.data })
}
