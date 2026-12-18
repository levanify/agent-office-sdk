import { placeFrom, type NonEmpty, type Touch } from '@office/core'
import type { Box } from '../model/address.ts'
import type { SheetId } from '../model/ids.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { isWholeColumns, isWholeRows } from './clearing.ts'
import { filledIn, spotsIn, type Here } from './edit-parts.ts'
import { amount } from './lasting.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { Recording } from './recording.ts'
import { changed, type Edges, type StyleChange } from './style-input.ts'
import { Touches } from './touching.ts'

export const tooLarge = (sheet: SheetReader, box: Box): boolean => !isWholeRows({ sheet }, box) && !isWholeColumns({ sheet }, box) && (box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1) > 2_000_000
const emptySize = (): LineSize => ({ hidden: false, level: amount(0), folded: false })
export function restyle(to: Recording, id: SheetId, box: Box, change: StyleChange): void {
  const sheet = to.sheet(id), { book } = to, rows = isWholeRows({ sheet }, box), columns = isWholeColumns({ sheet }, box), known = new Map<string, number>()
  const next = (style: number, edges: Edges): number => {
    const key = `${style}/${String(edges.left)}${String(edges.right)}${String(edges.top)}${String(edges.bottom)}`, found = known.get(key) ?? book.numberOfStyle(changed(book.style(style), change, edges))
    known.set(key, found)
    return found
  }
  const edges = (row: number, column: number): Edges => ({ left: column === box.fromColumn, right: column === box.toColumn, top: row === box.fromRow, bottom: row === box.toRow })
  const line = (size: LineSize | undefined, style: number): LineSize | undefined => {
    const { style: _old, ...rest } = size ?? emptySize()
    return style === 0 ? (rest.size === undefined && !rest.hidden && rest.level === 0 && !rest.folded ? undefined : rest) : { ...rest, style: amount(style) }
  }
  if (!rows && !columns) {
    for (const spot of spotsIn(sheet, box)) to.style(id, spot.row, spot.column, next(sheet.cell(spot.row, spot.column)?.style ?? inheritedStyle(sheet, spot.row, spot.column), edges(sheet.rows.positionOf(spot.row) ?? 0, sheet.columns.positionOf(spot.column) ?? 0)))
    return
  }
  const last = Math.min(box.toColumn, Math.max(sheet.used.columns, 1))
  if (columns) for (const [row, size] of sheet.rowSizes) if (size.style !== undefined) for (let c = box.fromColumn; c <= last; c++) { const column = sheet.columns.keyAt(c); if (column !== undefined && sheet.cell(row, column) === undefined) to.style(id, row, column, next(size.style, edges(sheet.rows.positionOf(row) ?? 0, c))) }
  for (const { row, column, at } of Array.from(filledIn(sheet, box))) to.style(id, row, column, next(sheet.cell(row, column)?.style ?? 0, edges(at.row, at.column)))
  const spans = (from: number, last: number): readonly number[] => Array.from({ length: last - from + 1 }, (_, i) => from + i)
  if (columns) to.columnSizes(id, new Map(spans(box.fromColumn, box.toColumn).flatMap((c) => { const key = sheet.columns.keyAt(c), size = key === undefined ? undefined : sheet.columnSizes.get(key); return key === undefined ? [] : [[key, line(size, next(size?.style ?? 0, edges(0, c)))] as const] })))
  else to.rowSizes(id, new Map(spans(box.fromRow, box.toRow).flatMap((r) => { const key = sheet.rows.keyAt(r), size = key === undefined ? undefined : sheet.rowSizes.get(key); return key === undefined ? [] : [[key, line(size, next(size?.style ?? 0, edges(r, 0)))] as const] })))
}
export function styleTouches(book: WorkbookReader, here: Here | undefined, change: StyleChange, otherwise: SheetId): NonEmpty<Touch> {
  const touches = new Touches(book)
  if (here !== undefined) { touches.boxes(here.sheet, [here.box], 'writes', 'format'); if (change.numberFormat !== undefined) touches.boxes(here.sheet, [here.box], 'writes', 'meaning') }
  return touches.done({ uses: placeFrom(otherwise), what: 'existence' })
}
