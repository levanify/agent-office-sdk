import { placeFrom, type NonEmpty, type Touch } from '@office/core'
import { marginTouches } from '@office/draw'
import { boxIn } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import {
  placeOfArea,
  placeOfCell,
  placeOfColumns,
  placeOfDefined,
  placeOfNote,
  placeOfRows,
  placeOfScenarios,
  placeOfTable,
} from '../model/place.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { columnKey, rowKey, type SheetId } from '../model/ids.ts'
import { linesOf } from './runs.ts'
import { sheetGoes } from './sheet-spans.ts'
import { coming, Touches } from './touching.ts'
import { same } from './same.ts'
import type { Table } from '../model/sheet-parts.ts'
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
function attached(touches: Touches, sheet: SheetReader | undefined, areas: readonly Area[]): void {
  styled(touches, sheet, areas, false)
  if (sheet !== undefined)
    touches.linksAndRules(
      sheet,
      areas.flatMap((area) => boxIn(sheet, area) ?? []),
    )
}
const areasOf = <T>(items: readonly Swap<T>[], areas: (item: T) => readonly Area[]): readonly Area[] =>
  items.flatMap(({ from, to }) => [...(from === undefined ? [] : areas(from)), ...(to === undefined ? [] : areas(to))])
const cellArea = ({ row, column }: { readonly row: Area['fromRow']; readonly column: Area['fromColumn'] }): Area => ({
  fromRow: row,
  toRow: row,
  fromColumn: column,
  toColumn: column,
})
const part = (sheet: SheetId, name: string): ReturnType<typeof placeFrom> => placeFrom(`${sheet}/${name}`)
const comesOrGoes = ({ from, to }: { readonly from?: unknown; readonly to?: unknown }): boolean =>
  from === undefined || to === undefined
const backTo = <T extends { readonly id: string }>(
  items: readonly Swap<T>[],
): readonly { readonly id: T['id']; readonly to: T | null }[] =>
  items.flatMap(({ from, to }) => {
    const id = to?.id ?? from?.id
    return id === undefined ? [] : [{ id, to: to ?? null }]
  })
const shapeOf = (t: Table | undefined): unknown => [
  t?.area,
  t?.headings,
  t?.totals,
  t?.columns.map((c) => [c.column, c.formula, c.total, c.totalFormula]),
]
function table(touches: Touches, sheet: SheetId, { from, to }: Swap<Table>): void {
  const id = from?.id ?? to?.id,
    reshaped = !same(shapeOf(from), shapeOf(to)),
    renamed = !same([from?.name, from?.columns], [to?.name, to?.columns])
  if (id === undefined) return
  touches.writes(placeOfTable(sheet, id), reshaped || renamed ? 'existence' : 'content')
  if (!same(from?.filter, to?.filter)) touches.writes(placeFrom(`${sheet}/filter/${id}`), 'content')
  for (const t of [from, to])
    if (t !== undefined && (reshaped || renamed))
      touches.uses(placeOfArea(sheet, reshaped ? t.area : { ...t.area, toRow: t.area.fromRow }), 'existence')
}

function touch(book: WorkbookReader, touches: Touches, step: Step): void {
  const sheet = 'sheet' in step && typeof step.sheet === 'string' ? book.sheet(step.sheet) : undefined
  switch (step.do) {
    case 'cells': {
      touches.contents(
        step.sheet,
        step.cells.flatMap((c) =>
          c.content === undefined && c.absent !== 'content' && c.absent !== 'both'
            ? []
            : [coming(c.row, c.column, c.content)],
        ),
      )
      const looks = step.cells.filter((c) => c.content === undefined && (c.style !== undefined || c.absent === 'style'))
      styled(
        touches,
        sheet,
        looks.map(cellArea),
        looks.some((c) => {
          const now = sheet?.cell(c.row, c.column)
          return (
            now !== undefined &&
            book.style(now.style).numberFormat !==
              (c.style === undefined ? undefined : step.styles[c.style]?.numberFormat)
          )
        }),
      )
      return
    }
    case 'rowsIn':
      for (const { first, count } of step.rows)
        touches.writes(placeOfRows(step.sheet, first, rowKey(first + count - 1)), 'existence')
      return
    case 'columnsIn':
      for (const { first, count } of step.columns)
        touches.writes(placeOfColumns(step.sheet, first, columnKey(first + count - 1)), 'existence')
      return
    case 'rowsOut':
      if (sheet !== undefined)
        touches.linesGone(
          step.sheet,
          linesOf(sheet.rows, step.rows).map(([fromRow, toRow]) => ({
            fromRow,
            toRow,
            fromColumn: 1,
            toColumn: sheet.columns.length,
          })),
          'rows',
        )
      return
    case 'columnsOut':
      if (sheet !== undefined)
        touches.linesGone(
          step.sheet,
          linesOf(sheet.columns, step.columns).map(([fromColumn, toColumn]) => ({
            fromColumn,
            toColumn,
            fromRow: 1,
            toRow: sheet.rows.length,
          })),
          'columns',
        )
      return
    case 'rowSizes':
      for (const { row } of step.items) touches.writes(placeOfRows(step.sheet, row), 'format')
      return
    case 'columnSizes':
      for (const { column } of step.items) touches.writes(placeOfColumns(step.sheet, column), 'format')
      return
    case 'merges':
      styled(
        touches,
        sheet,
        areasOf(step.items, (area) => [area]),
        false,
      )
      for (const area of areasOf(step.items, (a) => [a])) touches.writes(placeOfArea(step.sheet, area), 'existence')
      return
    case 'links':
      attached(
        touches,
        sheet,
        areasOf(step.items, (l) => [l.area]),
      )
      return
    case 'inputRules':
      attached(
        touches,
        sheet,
        areasOf(step.items, (r) => r.areas),
      )
      for (const { from, to } of step.items) touches.writes(placeFrom(from?.id ?? to?.id ?? step.sheet), 'content')
      return
    case 'formatRules':
      attached(
        touches,
        sheet,
        areasOf(step.items, (r) => r.areas),
      )
      return
    case 'scenarios':
      touches.writes(placeOfScenarios(step.sheet), 'content')
      return
    case 'pivots':
      for (const area of areasOf(step.items, (pivot) => [pivot.area]))
        touches.writes(placeOfArea(step.sheet, area), 'content')
      return
    case 'tables':
      for (const swap of step.items) table(touches, step.sheet, swap)
      return
    case 'notes':
      for (const { from, to } of step.items) {
        const note = from ?? to
        if (note !== undefined) {
          touches.writes(placeOfNote(step.sheet, note.row, note.column), 'content')
          touches.uses(placeOfCell(step.sheet, note.row, note.column), 'existence')
        }
      }
      return
    case 'drawings':
      for (const { from, to } of step.items)
        touches.writes(placeFrom(from?.id ?? to?.id ?? step.sheet), comesOrGoes({ from, to }) ? 'existence' : 'format')
      return
    case 'sparklines':
      styled(
        touches,
        sheet,
        areasOf(step.items, (l) => [l.at]),
        false,
      )
      return
    case 'filter':
      touches.writes(part(step.sheet, 'filter'), 'content')
      return
    case 'view':
    case 'standard':
      touches.writes(part(step.sheet, 'view'), 'format')
      return
    case 'page':
      touches.writes(part(step.sheet, 'page'), 'format')
      return
    case 'rangePolicies':
      touches.writes(part(step.sheet, 'rangePolicies'), 'content')
      return
    case 'protection':
      touches.writes(part(step.sheet, 'protection'), 'content')
      return
    case 'self':
      touches.writes(part(step.sheet, 'name'), 'content')
      return
    case 'sheetIn':
      touches.writes(placeFrom(step.sheet.id), 'existence')
      return
    case 'sheetOut':
      touches.take(sheetGoes(book, step.sheet))
      return
    case 'sheetMoved':
      touches.writes(placeFrom('sheets'), 'format')
      if (step.after !== null) touches.uses(placeFrom(step.after), 'existence')
      return
    case 'names':
      for (const { from, to } of step.items) {
        const name = from ?? to
        if (name !== undefined)
          touches.writes(placeOfDefined(name.name), comesOrGoes({ from, to }) ? 'existence' : 'content')
      }
      return
    case 'structure':
      touches.writes(placeFrom('structure'), 'content')
      return
    case 'calculation':
      touches.writes(placeFrom('calculation'), 'content')
      return
    case 'outside':
      touches.writes(placeFrom('outside'), 'content')
      return
    case 'title':
      touches.writes(placeFrom('title'), 'content')
      return
    case 'results':
      for (const { row, column } of step.cells) touches.uses(placeOfCell(step.sheet, row, column), 'content')
      return
    case 'picture':
    case 'kept':
      touches.writes(placeFrom(`kept/${step.path}`), 'content')
      return
    case 'comments':
      touches.take(
        marginTouches(book, {
          comments: backTo(step.items.filter(({ from, to }) => !same({ ...from, at: '' }, { ...to, at: '' }))),
        }),
      )
      for (const { from, to } of step.items)
        for (const c of [from, to]) if (c !== undefined) touches.uses(placeFrom(c.at), 'existence')
      return
    case 'citedLinks':
      touches.take(marginTouches(book, { links: backTo(step.items) }))
      return
    case 'went':
      return
    case 'sources':
      touches.take(marginTouches(book, { sources: backTo(step.items) }))
      return
  }
}
