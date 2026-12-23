import { boxOfReference } from './formula-reference.ts'
import type { Box } from '../model/address.ts'
import type { Formula } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { Table } from '../model/sheet-parts.ts'
import type { TableBox } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export function shapeOf(
  book: WorkbookReader,
  sheet: SheetReader,
  formula: Formula,
  row: number,
  column: number,
): string {
  return formula.parts
    .map((part) => {
      if (typeof part === 'string') return part
      const on = part.sheet === undefined ? sheet : book.sheet(part.sheet),
        box = on === undefined ? undefined : boxOfReference(on, part),
        { fixed } = part
      return box === undefined
        ? '#REF!'
        : `${part.sheet ?? ''}~${part.lastSheet ?? ''}~${part.shape}[${fixed.fromRow ? `$${box.fromRow}` : box.fromRow - row},${fixed.fromColumn ? `$${box.fromColumn}` : box.fromColumn - column},${fixed.toRow ? `$${box.toRow}` : box.toRow - row},${fixed.toColumn ? `$${box.toColumn}` : box.toColumn - column}]`
    })
    .join('|')
}

export interface ColumnFormula {
  readonly at: number
  readonly formula: Formula
  readonly style: number
}
export function columnFormula(
  book: WorkbookReader,
  sheet: SheetReader,
  column: ColumnKey,
  rows: readonly number[],
): ColumnFormula | undefined {
  const across = sheet.columns.positionOf(column)
  let found: ColumnFormula | undefined,
    shape: string | undefined,
    formulas = 0
  if (across === undefined) return undefined
  for (const at of rows) {
    const key = sheet.rows.keyAt(at),
      cell = key === undefined ? undefined : sheet.cell(key, column)
    if (cell === undefined) return undefined
    const { formula, style, typed } = cell
    if (formula === undefined) {
      if (typed === null) return undefined
      continue
    }
    const here = formula.kind === 'plain' ? shapeOf(book, sheet, formula, at, across) : undefined
    if (here === undefined || (shape !== undefined && here !== shape)) return undefined
    shape = here
    found ??= { at, formula, style }
    formulas++
  }
  return formulas * 2 > rows.length ? found : undefined
}

const longestNear = 5
export function rowsNear(
  { firstData, lastData }: Pick<TableBox, 'firstData' | 'lastData'>,
  from: number,
  to: number,
): readonly number[] {
  const rows: number[] = []
  for (let at = from - 1; at >= firstData && rows.length < longestNear; at--) rows.push(at)
  for (let at = to + 1; at <= lastData && rows.length < longestNear; at++) rows.push(at)
  return rows
}
export function cellsContinued(
  sheet: SheetReader,
  table: Table,
  { firstData, lastData }: Pick<TableBox, 'firstData' | 'lastData'>,
  from: number,
  to: number,
): readonly Box[] {
  const near = rowsNear({ firstData, lastData }, from, to),
    top = firstData < from ? firstData : to + 1,
    joining = !table.totals && lastData - to < longestNear ? [lastData + 1] : []
  return table.columns.flatMap(({ column, formula }) => {
    const across = sheet.columns.positionOf(column),
      calculates = near.some((at) => {
        const row = sheet.rows.keyAt(at)
        return row !== undefined && sheet.cell(row, column)?.formula !== undefined
      })
    return across === undefined || (formula === undefined && !calculates)
      ? []
      : [...near, ...joining, ...(formula === undefined ? [] : [top])].map((at) => ({
          fromRow: at,
          toRow: at,
          fromColumn: across,
          toColumn: across,
        }))
  })
}
