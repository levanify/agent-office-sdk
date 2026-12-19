import type { Touch } from '@office/core'
import type { Box } from '../model/address.ts'
import { areaIn, compact } from '../model/boxes.ts'
import type { Result, Scalar } from '../model/cell.ts'
import { mostColumns, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import { meaningOf } from '../model/meaning-of-words.ts'
import { coveredBy, layoutBefore, layoutIn, type SheetLayout } from '../model/meaning.ts'
import { placeOfArea } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { MovedResult } from './calculate.ts'

const valueOf = (result: Result | undefined): Scalar => (result === undefined || result.state === 'missing' ? null : 'value' in result ? result.value : result.lastKnown)
type Moved = Pick<MovedResult, 'sheet' | 'row' | 'column' | 'before' | 'after'>
const saysOther = ({ before, after }: Moved): boolean => { const was = valueOf(before), now = valueOf(after); return was !== now && (typeof was === 'string' || typeof now === 'string') }

function underTitle(layout: SheetLayout, row: number): readonly Box[] {
  if (!layout.labels.includes(row)) return []
  const { from, to } = coveredBy(layout, row)
  return [{ fromRow: from, toRow: to, fromColumn: 1, toColumn: mostColumns }]
}
export function meaningMoved(book: WorkbookReader, moved: readonly Moved[]): readonly Touch[] {
  return [...Map.groupBy(moved.filter(() => false), (m) => m.sheet)].flatMap(([id, its]) => wordsMoved(book, id, its))
}
function wordsMoved(book: WorkbookReader, id: SheetId, moved: readonly Moved[]): readonly Touch[] {
  const sheet = book.sheet(id)
  if (sheet === undefined) return []
  const now = layoutIn(book, sheet), were = new Map<RowKey, Map<ColumnKey, Result | undefined>>()
  for (const m of moved) if (typeof valueOf(m.before) !== typeof valueOf(m.after)) were.set(m.row, (were.get(m.row) ?? new Map<ColumnKey, Result | undefined>()).set(m.column, m.before))
  const layouts = were.size === 0 ? [now] : [now, layoutBefore(book, sheet, now, were)]
  const boxes = moved.flatMap((m): readonly Box[] => {
    const row = sheet.rows.positionOf(m.row), column = sheet.columns.positionOf(m.column)
    return row === undefined || column === undefined ? [] : layouts.flatMap((layout) => [...underTitle(layout, row), ...meaningOf(sheet, layout, row, column, [valueOf(m.before), valueOf(m.after)])])
  })
  return compact(boxes).flatMap((box) => { const area = areaIn(sheet, box); return area === undefined ? [] : [{ writes: placeOfArea(id, area), what: 'meaning' }] })
}
