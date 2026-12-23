import { placeFrom, type NonEmpty, type Refusal, type Touch } from '@office/core'
import type { Run } from '../model/axis.ts'
import { columnKey, rowKey, type SheetId } from '../model/ids.ts'
import { digitOf, shownOfPixels } from '../model/column-width.ts'
import { placeOfColumns, placeOfRows } from '../model/place.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { keepDrawings } from './geometry.ts'
import { keptSize, plainSize } from './kept-size.ts'
import { columnsIn, rowsIn } from './new-keys.ts'
import type { Recording } from './recording.ts'
import { missing, saysNo } from './refusing.ts'
import { columnBoxes, rowBoxes } from './said-lines.ts'
import { whyProtected } from './writing.ts'

export interface Lines {
  readonly sheet: SheetId
  readonly rows?: readonly Run<'RowKey'>[] | undefined
  readonly columns?: readonly Run<'ColumnKey'>[] | undefined
}
export function linesCheck(
  book: WorkbookReader,
  { sheet: id, rows, columns }: Lines,
): Refusal<'deleted' | 'not_allowed'> | undefined {
  const sheet = book.sheet(id),
    there =
      sheet !== undefined &&
      (rows === undefined || rowBoxes(sheet, rows) !== undefined) &&
      (columns === undefined || columnBoxes(sheet, columns) !== undefined)
  return sheet === undefined || !there
    ? missing('One of those rows or columns')
    : saysNo(
        whyProtected(
          sheet,
          rows === undefined ? 'formatColumns' : 'formatRows',
          rows === undefined ? 'changing columns' : 'changing rows',
        ),
      )
}
export function linesTouches({ sheet, rows = [], columns = [] }: Lines): NonEmpty<Touch> {
  const all = [
      ...rows.map((r) => placeOfRows(sheet, r.first, rowKey(r.first + r.count - 1))),
      ...columns.map((c) => placeOfColumns(sheet, c.first, columnKey(c.first + c.count - 1))),
    ],
    [first = placeFrom(sheet), ...rest] = all
  return [{ writes: first, what: 'format' }, ...rest.map((writes) => ({ writes, what: 'format' as const }))]
}
export function changeLines(
  to: Recording,
  { sheet: id, rows = [], columns = [] }: Lines,
  change: (size: LineSize, key: number, way: 'row' | 'column') => LineSize,
): void {
  const sheet = to.sheet(id)
  keepDrawings(to, id, () => {
    if (rows.length > 0)
      to.rowSizes(
        id,
        new Map(rowsIn(rows).map((key) => [key, keptSize(change(sheet.rowSizes.get(key) ?? plainSize(), key, 'row'))])),
      )
    if (columns.length > 0)
      to.columnSizes(
        id,
        new Map(
          columnsIn(columns).map((key) => [
            key,
            keptSize(change(sheet.columnSizes.get(key) ?? plainSize(), key, 'column')),
          ]),
        ),
      )
  })
}
export const widthOfPoints = (book: WorkbookReader, points: number): number =>
  Math.round(Math.max(0, shownOfPixels(points / 0.75, digitOf(book.style(0).font))) * 100) / 100
