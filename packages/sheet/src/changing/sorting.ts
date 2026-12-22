import { isRefusal, refuse, type Refusal } from '@office/core'
import { compareText } from '@office/draw'
import type { Box } from '../model/address.ts'
import type { Run } from '../model/axis.ts'
import { boxIn, crosses } from '../model/boxes.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import { effectiveColours } from '../calculator/effective-colours.ts'
import { rowKey, type ColumnKey, type RowKey } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { spotsIn, type Here } from './edit-parts.ts'
import { columnSaid } from '../calculator/filtering.ts'
import { whyNotShift } from './holds-positions.ts'
import { whyNotFrozen } from './became-values.ts'
import { pivotBoxes } from './pivots.ts'
import { blocksOf } from './splitting.ts'
import { nameOf, whyLocked, whyProtected, type WhyNot } from './writing.ts'

interface Colours {
  readonly fill?: string | undefined
  readonly font?: string | undefined
}
export interface SortKey extends Colours {
  readonly column: ColumnKey
  readonly down: boolean
}
const kind = (value: Scalar): number =>
  value === null
    ? 4
    : typeof value === 'number'
      ? 0
      : typeof value === 'string'
        ? 1
        : typeof value === 'boolean'
          ? 2
          : 3
function compareCells(a: Scalar, b: Scalar, down: boolean): number {
  const ka = kind(a),
    kb = kind(b),
    way = down ? -1 : 1
  if (ka === 4 || kb === 4) return ka === kb ? 0 : ka === 4 ? 1 : -1
  if (ka !== kb) return (ka - kb) * way
  if (typeof a === 'number' && typeof b === 'number') return (a < b ? -1 : a > b ? 1 : 0) * way
  if (typeof a === 'string' && typeof b === 'string') return compareText(a, b) * way
  return typeof a === 'boolean' && typeof b === 'boolean' ? (Number(a) - Number(b)) * way : 0
}
const visibleRows = (sheet: SheetReader, box: Box): readonly RowKey[] =>
  Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i) => sheet.rows.keyAt(box.fromRow + i))
    .filter((r) => r !== undefined)
    .filter((r) => sheet.rowSizes.get(r)?.hidden !== true)
export function sortedRows(
  book: WorkbookReader,
  sheet: SheetReader,
  box: Box,
  keys: readonly SortKey[],
): readonly RowKey[] {
  let colours: ReturnType<typeof effectiveColours> | undefined
  const value = (row: RowKey, key: SortKey): Scalar => {
    const wanted = key.fill ?? key.font
    if (wanted === undefined) return shownValue(sheet.cell(row, key.column))
    colours ??= effectiveColours(book, sheet)
    return colours(row, key.column, key.fill === undefined ? 'font' : 'fill')?.toUpperCase() === wanted.toUpperCase()
      ? 0
      : 1
  }
  const rows = visibleRows(sheet, box).map((row) => ({ row, values: keys.map((k) => value(row, k)) }))
  return rows
    .sort((a, b) => {
      for (const [i, key] of keys.entries()) {
        const order = compareCells(a.values[i] ?? null, b.values[i] ?? null, key.down)
        if (order !== 0) return order
      }
      return 0
    })
    .map((r) => r.row)
}
export function sortKeys(
  sheet: SheetReader,
  box: Box,
  by: readonly (Colours & { readonly column: string; readonly descending?: boolean | undefined })[],
  headings: boolean,
): readonly SortKey[] | Refusal<'invalid'> {
  const keys: SortKey[] = []
  for (const { column, descending = false, fill, font } of by) {
    if (fill !== undefined && font !== undefined)
      return refuse('invalid', 'Choose either a fill colour or a font colour for each sort level')
    const found = columnSaid(sheet, box, column, headings)
    if (isRefusal(found)) return found
    keys.push({ column: found, down: descending, fill, font })
  }
  return keys
}
export function runsInOrder(keys: readonly RowKey[]): readonly Run<'RowKey'>[] {
  const runs: Run<'RowKey'>[] = []
  for (const key of keys) {
    const last = runs.at(-1)
    if (last !== undefined && last.first + last.count === key)
      runs[runs.length - 1] = { first: last.first, count: rowKey(last.count + 1) }
    else runs.push({ first: key, count: rowKey(1) })
  }
  return runs
}
export const sortReasons = [
  'deleted',
  'not_allowed',
  'unsupported',
  'would_split',
  'pivot',
  'missing_number',
  'unconfirmed',
] as const
export function whyNotSort(
  book: WorkbookReader,
  { sheet, box }: Here,
  keys: readonly SortKey[],
  oldIsFine: boolean,
): WhyNot<(typeof sortReasons)[number]> | undefined {
  const split = (what: string, at: Box): WhyNot<'would_split'> => ({
    reason: 'would_split',
    message: `${what} in ${nameOf(sheet, at)} cannot be sorted. Leave it out of the range, or remove it first`,
  })
  const merge = sheet.parts.merges.flatMap((m) => boxIn(sheet, m) ?? []).find((m) => crosses(m, box)),
    block = blocksOf(sheet).find((b) => crosses(b.box, box)),
    pivot = pivotBoxes(book, sheet).find((b) => crosses(b, box)),
    rows = visibleRows(sheet, box)
  const stopped = whyNotShift(book) ?? whyProtected(sheet, 'sort', 'sorting')
  if (stopped !== undefined) return stopped
  if (merge !== undefined) return split('The merged cell', merge)
  if (block !== undefined)
    return split(block.kind === 'array' ? 'The array formula' : 'The sensitivity table', block.box)
  if (pivot !== undefined)
    return { reason: 'pivot', message: `${nameOf(sheet, pivot)} is a pivot table, which only Excel can change` }
  for (const row of rows)
    for (const [column, cell] of sheet.cellsIn(row) ?? []) {
      const c = sheet.columns.positionOf(column) ?? 0,
        r = sheet.rows.positionOf(row) ?? 0
      if (
        c >= box.fromColumn &&
        c <= box.toColumn &&
        (cell.spilledFrom !== undefined || cell.formula?.kind === 'dynamic')
      )
        return split('A formula that fills several cells,', { fromRow: r, toRow: r, fromColumn: c, toColumn: c })
    }
  return (
    whyNotFrozen(
      sheet,
      rows.flatMap((row) => keys.map((k) => ({ row, column: k.column }))),
      oldIsFine,
    ) ?? (sheet.parts.protection === null ? undefined : whyLocked(book, sheet, spotsIn(sheet, box)))
  )
}
