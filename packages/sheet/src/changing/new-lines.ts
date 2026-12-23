import { visibility } from '../model/line-visibility.ts'
import { placeFrom, type NonEmpty, type Touch } from '@office/core'
import { mostColumns, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import { coveredBy, layoutIn, namesUnit } from '../model/meaning.ts'
import { placeOfCell, placeOfColumns, placeOfRows } from '../model/place.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { keptSize } from './kept-size.ts'
import { amount } from './lasting.ts'
import type { Recording } from './recording.ts'
import { cellsContinued } from '../calculator/column-formula.ts'
import { fillColumns } from './put-writes.ts'
import { namesAdded, wantedHeading } from './heading-names.ts'
import { edgesOpened } from './table-growth.ts'
import { coming, Touches, type Coming } from './touching.ts'
import type { Write } from './writes.ts'
import { reachOf } from './reach-of-formulas.ts'

const beside = (above: LineSize | undefined, below: LineSize | undefined): LineSize | undefined => {
  if (above === undefined) return undefined
  const { size, ...rest } = above
  const closedLevels = (above.closedLevels ?? 0) & (below?.closedLevels ?? 0)
  return keptSize(
    visibility(
      {
        ...rest,
        ...(size === undefined || size === 0 ? {} : { size }),
        level: amount(Math.min(above.level, below?.level ?? 0)),
        folded: false,
      },
      { manual: false, filtered: false, closedLevels },
    ),
  )
}
export function rowsLikeAbove(to: Recording, id: SheetId, rows: readonly RowKey[]): void {
  const sheet = to.sheet(id),
    [first] = rows,
    at = first === undefined ? undefined : sheet.rows.positionOf(first),
    above = at === undefined ? undefined : sheet.rows.keyAt(at - 1),
    below = at === undefined ? undefined : sheet.rows.keyAt(at + rows.length)
  if (above === undefined || at === undefined) return
  const size = beside(sheet.rowSizes.get(above), below === undefined ? undefined : sheet.rowSizes.get(below))
  to.rowSizes(id, new Map(rows.map((row) => [row, size])))
  const heads = new Set(
      tableBoxes(sheet).flatMap(({ box, table }) =>
        table.headings && box.fromRow === at - 1 ? table.columns.map((c) => c.column) : [],
      ),
    ),
    under = below === undefined ? undefined : sheet.cellsIn(below)
  for (const [column, cell] of sheet.cellsIn(above) ?? []) {
    const model = heads.has(column) ? under?.get(column) : cell
    if (model !== undefined) for (const row of rows) to.style(id, row, column, model.style)
  }
  for (const { table, box, firstData, lastData } of tableBoxes(sheet))
    if (at > box.fromRow && at >= firstData && at + rows.length - 1 <= lastData) fillColumns(to, id, table, rows)
}
export function columnsLikeLeft(to: Recording, id: SheetId, columns: readonly ColumnKey[]): void {
  const sheet = to.sheet(id),
    [first] = columns,
    at = first === undefined ? undefined : sheet.columns.positionOf(first),
    left = at === undefined ? undefined : sheet.columns.keyAt(at - 1),
    right = at === undefined ? undefined : sheet.columns.keyAt(at + columns.length)
  if (left === undefined) return
  const size = beside(sheet.columnSizes.get(left), right === undefined ? undefined : sheet.columnSizes.get(right))
  to.columnSizes(id, new Map(columns.map((column) => [column, size])))
  for (const [row, line] of sheet.filledRows) {
    const cell = line.get(left)
    if (cell !== undefined) for (const column of columns) to.style(id, row, column, cell.style)
  }
}

const numbers = (writes: readonly Write[]): readonly Write[] =>
  writes.filter((w) => w.content.formula !== undefined || typeof w.content.typed === 'number')
const comingIn = (writes: readonly Write[]): readonly Coming[] => writes.map((w) => coming(w.row, w.column, w.content))
export function rowGap(
  sheet: SheetReader,
  before: RowKey,
): { readonly above: RowKey | undefined; readonly below: RowKey | undefined; readonly at: number } | undefined {
  const below = sheet.rows.nearest(before, 'down'),
    at = below === undefined ? undefined : sheet.rows.positionOf(below)
  return at === undefined ? undefined : { above: sheet.rows.keyAt(at - 1), below, at }
}
export function columnGap(
  sheet: SheetReader,
  before: ColumnKey,
): { readonly left: ColumnKey | undefined; readonly right: ColumnKey | undefined; readonly at: number } | undefined {
  const right = sheet.columns.nearest(before, 'down'),
    at = right === undefined ? undefined : sheet.columns.positionOf(right)
  return at === undefined ? undefined : { left: sheet.columns.keyAt(at - 1), right, at }
}
export function openingRows(
  book: WorkbookReader,
  id: SheetId,
  before: RowKey,
  writes: readonly Write[],
): NonEmpty<Touch> {
  const touches = new Touches(book),
    sheet = book.sheet(id),
    gap = sheet === undefined ? undefined : rowGap(sheet, before)
  if (sheet !== undefined && gap !== undefined) {
    const { above, below, at } = gap,
      filled = [...new Set(numbers(writes).map((w) => w.column))],
      places = filled.map((c) => sheet.columns.positionOf(c) ?? 0)
    touches.tables(sheet, (box) => box.fromRow < at && box.toRow + 1 >= at)
    touches.boxes(sheet, edgesOpened(sheet, at, 'rows'), 'uses', 'content')
    for (const { table, box, firstData, lastData } of tableBoxes(sheet))
      if (at > box.fromRow && at >= firstData && at <= lastData)
        touches.boxes(sheet, cellsContinued(sheet, table, { firstData, lastData }, at, at - 1), 'uses', 'content')
    touches.opens(
      above === undefined ? 'start' : placeOfRows(id, above),
      below === undefined ? 'end' : placeOfRows(id, below),
    )
    for (const total of reachOf(book).totalsOver(
      sheet.id,
      places.map((c) => ({ fromRow: at - 1, toRow: at, fromColumn: c, toColumn: c })),
      'across',
    ))
      touches.joins(placeOfCell(total.sheet, total.row, total.column))
    for (const column of filled)
      for (const row of [above, below]) if (row !== undefined) touches.uses(placeOfCell(id, row, column), 'meaning')
  }
  if (
    sheet !== undefined &&
    gap !== undefined &&
    writes.some(({ content: { typed } }) => typeof typed === 'string' && namesUnit(typed))
  ) {
    const { from, to } = coveredBy(layoutIn(book, sheet), gap.at)
    touches.boxes(sheet, [{ fromRow: from, toRow: to, fromColumn: 1, toColumn: mostColumns }], 'writes', 'meaning')
  }
  touches.formulas(
    id,
    comingIn(writes).flatMap((c) => c.formula ?? []),
  )
  return touches.done({ uses: placeFrom(id), what: 'existence' })
}
export function openingColumns(
  book: WorkbookReader,
  id: SheetId,
  before: ColumnKey,
  columns: readonly ColumnKey[],
  writes: readonly Write[],
): NonEmpty<Touch> {
  const touches = new Touches(book),
    sheet = book.sheet(id),
    gap = sheet === undefined ? undefined : columnGap(sheet, before)
  if (sheet !== undefined && gap !== undefined) {
    const { left, right, at } = gap,
      filled = [...new Set(numbers(writes).map((w) => w.row))],
      places = filled.map((r) => sheet.rows.positionOf(r) ?? 0)
    touches.tables(sheet, (box) => box.fromColumn < at && box.toColumn + 1 >= at)
    touches.boxes(sheet, edgesOpened(sheet, at, 'columns'), 'uses', 'content')
    for (const { table, box } of tableBoxes(sheet))
      if (at > box.fromColumn && at <= box.toColumn)
        touches.headings(
          table,
          namesAdded(
            table,
            columns.map((column) => {
              const own = writes.find((w) => w.row === table.area.fromRow && w.column === column)
              return own === undefined || !table.headings ? '' : wantedHeading(own.content)
            }),
          ).flatMap((given) => given.tried),
        )
    touches.opens(
      left === undefined ? 'start' : placeOfColumns(id, left),
      right === undefined ? 'end' : placeOfColumns(id, right),
    )
    for (const total of reachOf(book).totalsOver(
      sheet.id,
      places.map((r) => ({ fromRow: r, toRow: r, fromColumn: at - 1, toColumn: at })),
      'across',
    ))
      touches.joins(placeOfCell(total.sheet, total.row, total.column))
    for (const row of filled)
      for (const column of [left, right])
        if (column !== undefined) touches.uses(placeOfCell(id, row, column), 'meaning')
  }
  touches.formulas(
    id,
    comingIn(writes).flatMap((c) => c.formula ?? []),
  )
  return touches.done({ uses: placeFrom(id), what: 'existence' })
}
