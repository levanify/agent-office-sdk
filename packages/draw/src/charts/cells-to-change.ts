import type { Value } from './chart-spec.ts'
import type { NewCell } from './workbook-cells.ts'
import type { Column, TableSource } from './table-layout.ts'

export interface CellChange extends NewCell { readonly before: Value | undefined; readonly typed: boolean; readonly reformat: boolean; readonly gone: boolean }

const formatAt = (column: Column, own: ReadonlyMap<number, string>, row: number): string | undefined => { const format = row < 0 ? undefined : own.get(row) ?? column.format; return format === 'General' ? undefined : format }
const longest = (columns: readonly Column[]): number => columns.reduce((most, c) => Math.max(most, c.values.length), 0)
const valueAt = (column: Column, row: number): Value => (row < 0 ? column.heading : column.values[row] ?? null)

export function cellChanges(columns: readonly Column[], before: readonly Column[] | undefined, at: Pick<TableSource, 'row' | 'column'>): readonly CellChange[] {
  const rows = longest(columns), rowsBefore = before === undefined ? -1 : longest(before), found: CellChange[] = []
  for (let i = 0; i < Math.max(columns.length, before?.length ?? 0); i++) {
    const next = columns[i], old = before?.[i], formats = new Map(next?.formats ?? []), oldFormats = new Map(old?.formats ?? []), typed = next !== undefined && next.id === old?.id && rows === rowsBefore
    for (let row = -1; row < Math.max(rows, rowsBefore); row++) {
      const gone = next === undefined || row >= rows, was = old === undefined || row >= rowsBefore ? undefined : valueAt(old, row), value = gone ? null : valueAt(next, row), format = gone || typeof value !== 'number' ? undefined : formatAt(next, formats, row)
      const reformat = typeof value === 'number' && old !== undefined && format !== formatAt(old, oldFormats, row), words = row < 0 || next?.words === true
      if (was === undefined ? gone : !gone && was === value && !reformat) continue
      found.push({ row: at.row + 1 + row, column: at.column + i, value, words, format, before: was, typed, reformat, gone })
    }
  }
  return found
}
