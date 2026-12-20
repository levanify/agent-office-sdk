import { duplicateKeys, refuse, type DuplicateKeys, type Refusal } from '@office/core'
import { columnPosition, type Box } from './address.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader } from './workbook.ts'

interface Duplicate { readonly row: number; readonly id: RowKey; readonly kept: number }
export interface Duplicates { readonly removed: readonly Duplicate[] }
export function duplicateRows(sheet: SheetReader, box: Box, options: DuplicateKeys): Duplicates | Refusal<'invalid'> {
  const parsed = duplicateKeys.safeParse(options)
  if (!parsed.success) return refuse('invalid', 'Choose between one and 64 key columns by letter')
  const { keys, matchCase = false, headings = true, keep = 'first' } = parsed.data
  const first = box.fromRow + (headings ? 1 : 0), last = box.toRow, count = last - first + 1
  if (count < 1 || count > 10_000 || count * keys.length > 100_000) return refuse('invalid', 'Select up to 10,000 data rows with at most 100,000 key cells')
  const columns = new Set<ColumnKey>()
  for (const key of keys) {
    const n = columnPosition(key), c = sheet.columns.keyAt(n)
    if (c === undefined || n < box.fromColumn || n > box.toColumn || columns.has(c)) return refuse('invalid', 'Use distinct key columns in the selected range. Check ' + key)
    columns.add(c)
  }
  const kept = new Map<string, number>(), removed: Duplicate[] = []
  let length = 0
  for (let i = 0; i < count; i++) {
    const row = keep === 'first' ? first + i : last - i, id = sheet.rows.keyAt(row)
    if (id === undefined) return refuse('invalid', 'Select rows that are still present')
    const values = []
    for (const column of columns) {
      const cell = sheet.cell(id, column)
      if (cell?.formula !== undefined || cell?.spilledFrom !== undefined) return refuse('invalid', 'Choose literal keys. Row ' + row + ' contains a calculated key')
      const value = cell?.typed ?? null
      values.push(!matchCase && typeof value === 'string' ? value.toLowerCase() : value)
    }
    const key = JSON.stringify(values), same = kept.get(key)
    length += key.length
    if (length > 4_000_000) return refuse('invalid', 'Select a smaller range. Key text exceeds four million characters')
    if (same === undefined) { kept.set(key, row); continue }
    for (const col of sheet.cellsIn(id)?.keys() ?? []) {
      const position = sheet.columns.positionOf(col)
      if (position !== undefined && (position < box.fromColumn || position > box.toColumn)) return refuse('invalid', 'Row ' + row + ' also has cells outside the selection. Select the full record before removing rows')
    }
    removed.push({ row, id, kept: same })
  }
  return { removed: keep === 'first' ? removed : removed.reverse() }
}
