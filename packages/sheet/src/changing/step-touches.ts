import { placeFrom, type NonEmpty, type Touch } from '@office/core'
import { boxIn } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import { placeOfArea, placeOfCell, placeOfColumns, placeOfDefined, placeOfNote, placeOfRows } from '../model/place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { columnKey, rowKey, type SheetId } from '../model/ids.ts'
import { linesOf } from './runs.ts'
import { coming, Touches } from './touching.ts'
import type { Step, Swap } from './step.ts'

export function stepTouches(book: WorkbookReader, steps: readonly Step[]): NonEmpty<Touch> {
  const touches = new Touches(book)
  for (const step of steps) touch(book, touches, step)
  return touches.done({ uses: placeFrom('title'), what: 'content' })
}
function styled(touches: Touches, sheet: SheetReader | undefined, areas: readonly Area[], numbers: boolean): void {
  if (sheet === undefined) return
  const boxes = areas.flatMap((area) => boxIn(sheet, area) ?? [])
  touches.boxes(sheet, boxes, 'writes', 'format')
  if (numbers) touches.boxes(sheet, boxes, 'writes', 'meaning')
}
const areasOf = <T>(items: readonly Swap<T>[], areas: (item: T) => readonly Area[]): readonly Area[] => items.flatMap(({ from, to }) => [...(from === undefined ? [] : areas(from)), ...(to === undefined ? [] : areas(to))])
const cellArea = ({ row, column }: { readonly row: Area['fromRow']; readonly column: Area['fromColumn'] }): Area => ({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
const part = (sheet: SheetId, name: string): ReturnType<typeof placeFrom> => placeFrom(`${sheet}/${name}`)

function touch(book: WorkbookReader, touches: Touches, step: Step): void {
  const sheet = 'sheet' in step && typeof step.sheet === 'string' ? book.sheet(step.sheet) : undefined
  switch (step.do) {
    case 'cells': {
      touches.contents(step.sheet, step.cells.flatMap((c) => (c.content === undefined && c.absent !== 'content' && c.absent !== 'both' ? [] : [coming(c.row, c.column, c.content)])))
      const looks = step.cells.filter((c) => c.content === undefined && (c.style !== undefined || c.absent === 'style'))
      styled(touches, sheet, looks.map(cellArea), looks.some((c) => { const now = sheet?.cell(c.row, c.column); return now !== undefined && book.style(now.style).numberFormat !== (c.style === undefined ? undefined : step.styles[c.style]?.numberFormat) }))
      return
    }
    case 'rowsIn': for (const { first, count } of step.rows) touches.writes(placeOfRows(step.sheet, first, rowKey(first + count - 1)), 'existence'); return
    case 'columnsIn': for (const { first, count } of step.columns) touches.writes(placeOfColumns(step.sheet, first, columnKey(first + count - 1)), 'existence'); return
    case 'rowsOut': if (sheet !== undefined) touches.linesGone(step.sheet, linesOf(sheet.rows, step.rows).map(([fromRow, toRow]) => ({ fromRow, toRow, fromColumn: 1, toColumn: sheet.columns.length })), 'rows'); return
    case 'columnsOut': if (sheet !== undefined) touches.linesGone(step.sheet, linesOf(sheet.columns, step.columns).map(([fromColumn, toColumn]) => ({ fromColumn, toColumn, fromRow: 1, toRow: sheet.rows.length })), 'columns'); return
    case 'rowSizes': for (const { row } of step.items) touches.writes(placeOfRows(step.sheet, row), 'format'); return
    case 'columnSizes': for (const { column } of step.items) touches.writes(placeOfColumns(step.sheet, column), 'format'); return
    case 'merges': styled(touches, sheet, areasOf(step.items, (area) => [area]), false); for (const area of areasOf(step.items, (a) => [a])) touches.writes(placeOfArea(step.sheet, area), 'existence'); return
    case 'links': styled(touches, sheet, areasOf(step.items, (l) => [l.area]), false); return
    case 'inputRules': styled(touches, sheet, areasOf(step.items, (r) => r.areas), false); for (const { from, to } of step.items) touches.writes(placeFrom(from?.id ?? to?.id ?? step.sheet), 'content'); return
    case 'formatRules': styled(touches, sheet, areasOf(step.items, (r) => r.areas), false); return
    case 'tables': for (const { from, to } of step.items) touches.writes(placeFrom(from?.id ?? to?.id ?? step.sheet), 'content'); return
    case 'notes': for (const { from, to } of step.items) { const note = from ?? to; if (note !== undefined) { touches.writes(placeOfNote(step.sheet, note.row, note.column), 'content'); touches.uses(placeOfCell(step.sheet, note.row, note.column), 'existence') } } return
    case 'drawings': for (const { from, to } of step.items) touches.writes(placeFrom(from?.id ?? to?.id ?? step.sheet), 'format'); return
    case 'sparklines': styled(touches, sheet, areasOf(step.items, (l) => [l.at]), false); return
    case 'filter': touches.writes(part(step.sheet, 'filter'), 'content'); return
    case 'view': case 'standard': touches.writes(part(step.sheet, 'view'), 'format'); return
    case 'page': touches.writes(part(step.sheet, 'page'), 'format'); return
    case 'protection': touches.writes(part(step.sheet, 'protection'), 'content'); return
    case 'self': touches.writes(part(step.sheet, 'name'), 'content'); return
    case 'sheetIn': touches.writes(placeFrom(step.sheet.id), 'existence'); return
    case 'sheetOut': touches.writes(placeFrom(step.sheet), 'existence'); return
    case 'sheetMoved': touches.writes(placeFrom('sheets'), 'format'); return
    case 'names': for (const { from, to } of step.items) { const name = from ?? to; if (name !== undefined) touches.writes(placeOfDefined(name.name), 'content') } return
    case 'calculation': touches.writes(placeFrom('calculation'), 'content'); return
    case 'outside': touches.writes(placeFrom('outside'), 'content'); return
    case 'title': touches.writes(placeFrom('title'), 'content'); return
    case 'results': for (const { row, column } of step.cells) touches.uses(placeOfCell(step.sheet, row, column), 'content'); return
    case 'kept': touches.writes(placeFrom(`kept/${step.path}`), 'content'); return
    case 'comments': case 'citedLinks': case 'sources': for (const { from, to } of step.items) touches.writes(placeFrom(from?.id ?? to?.id ?? 'margin'), 'content'); return
  }
}
