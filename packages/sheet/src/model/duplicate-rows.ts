import { Result } from 'effect'
import { readAs, duplicateKeys, refuse, type DuplicateKeys, type Refusal } from '@office/core'
import { columnPosition, type Box } from './address.ts'
import { pictureIn, shownValue } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader } from './workbook.ts'

interface Duplicate {
  readonly row: number
  readonly id: RowKey
  readonly kept: number
}
export interface Duplicates {
  readonly removed: readonly Duplicate[]
  readonly keys: readonly ColumnKey[]
}
export function duplicateRows(sheet: SheetReader, box: Box, options: DuplicateKeys): Duplicates | Refusal<'invalid'> {
  const parsed = readAs(duplicateKeys, options)
  if (Result.isFailure(parsed)) return refuse('invalid', 'Choose between one and 64 key columns by letter')
  const { keys, matchCase = false, headings = true, keep = 'first' } = parsed.success
  const first = box.fromRow + (headings ? 1 : 0),
    last = box.toRow,
    count = last - first + 1
  if (count < 1 || count > 100_000 || count * keys.length > 500_000)
    return refuse('invalid', 'Select up to 100,000 data rows with at most 500,000 key cells')
  const columns = new Set<ColumnKey>()
  for (const key of keys) {
    const n = columnPosition(key),
      c = sheet.columns.keyAt(n)
    if (c === undefined || n < box.fromColumn || n > box.toColumn || columns.has(c))
      return refuse('invalid', 'Use distinct key columns in the selected range. Check ' + key)
    columns.add(c)
  }
  const kept = new Map<string, number>(),
    removed: Duplicate[] = []
  let length = 0
  for (let i = 0; i < count; i++) {
    const row = keep === 'first' ? first + i : last - i,
      id = sheet.rows.keyAt(row)
    if (id === undefined) return refuse('invalid', 'Select rows that are still present')
    const values = []
    for (const column of columns) {
      const cell = sheet.cell(id, column)
      if (cell?.result !== undefined && cell.result.state !== 'calculated' && cell.result.state !== 'saved')
        return refuse(
          'invalid',
          'Calculate the workbook first. The key in row ' + row + ' is out of date, may be old or has no result yet',
        )
      const value = shownValue(cell),
        picture = pictureIn(cell)?.part
      if (picture !== undefined) values.push({ picture })
      else values.push(!matchCase && typeof value === 'string' ? value.toLowerCase() : value)
    }
    const key = JSON.stringify(values),
      same = kept.get(key)
    length += key.length
    if (length > 20_000_000) return refuse('invalid', 'Select a smaller range. Key text exceeds 20 million characters')
    if (same === undefined) {
      kept.set(key, row)
      continue
    }
    for (const col of sheet.cellsIn(id)?.keys() ?? []) {
      const position = sheet.columns.positionOf(col)
      if (position !== undefined && (position < box.fromColumn || position > box.toColumn))
        return refuse(
          'invalid',
          'Row ' + row + ' also has cells outside the selection. Select the full record before removing rows',
        )
    }
    removed.push({ row, id, kept: same })
  }
  return { removed: keep === 'first' ? removed : removed.reverse(), keys: [...columns] }
}
