import type { Comment, Frame } from '@office/draw'
import { isHiddenDrawing } from '../model/drawing-place.ts'
import { frameOfDrawing } from '../layout/drawings.ts'
import type { SheetMetrics } from '../layout/sheet-metrics.ts'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { readAreaName } from '../model/place.ts'
import type { Drawing, Filter, InputRule, Note } from '../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { isInside, type Spot } from './states/choosing.ts'

export interface FilterButton {
  readonly spot: Spot
  readonly filter: Filter
  readonly table: string | undefined
  readonly active: boolean
}
export interface Choosable {
  readonly boxes: readonly Box[]
  readonly rule: InputRule
}
export interface Placed {
  readonly drawing: Drawing
  readonly frame: Frame
}
export interface SheetMarks {
  readonly notes: ReadonlyMap<string, Note>
  readonly comments: ReadonlyMap<string, readonly Comment[]>
  readonly filters: ReadonlyMap<string, FilterButton>
  readonly lists: readonly Choosable[]
  readonly drawings: readonly Placed[]
  readonly rowBreaks: readonly number[]
  readonly columnBreaks: readonly number[]
  readonly printAreas: readonly Box[]
}
export const spotKey = (row: number, column: number): string => `${row}:${column}`
function buttonsOf(
  sheet: SheetReader,
  filter: Filter,
  table: string | undefined,
): readonly (readonly [string, FilterButton])[] {
  const box = boxIn(sheet, filter.area)
  return box === undefined || box.toColumn - box.fromColumn > 2_000
    ? []
    : Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i) => {
        const spot = { row: box.fromRow, column: box.fromColumn + i },
          key = sheet.columns.keyAt(spot.column)
        return [
          spotKey(spot.row, spot.column),
          { spot, filter, table, active: filter.columns.some((c) => c.column === key) },
        ] as const
      })
}
export function marksOf(book: WorkbookReader, sheet: SheetReader, metrics: SheetMetrics): SheetMarks {
  const notes = new Map<string, Note>(),
    comments = new Map<string, readonly Comment[]>(),
    { parts } = sheet
  for (const note of parts.notes) {
    const row = sheet.rows.positionOf(note.row),
      column = sheet.columns.positionOf(note.column)
    if (row !== undefined && column !== undefined) notes.set(spotKey(row, column), note)
  }
  for (const comment of book.margin.comments) {
    const named = readAreaName(comment.at)
    if (named?.sheet !== sheet.id || !comment.open) continue
    const row = named.rows === undefined ? 1 : sheet.rows.positionOf(named.rows.from),
      column = named.columns === undefined ? 1 : sheet.columns.positionOf(named.columns.from),
      key = row === undefined || column === undefined ? undefined : spotKey(row, column)
    if (key !== undefined) comments.set(key, [...(comments.get(key) ?? []), comment])
  }
  const filters = new Map([
    ...(parts.filter === null ? [] : buttonsOf(sheet, parts.filter, undefined)),
    ...parts.tables.flatMap((t) => (t.filter === undefined || !t.headings ? [] : buttonsOf(sheet, t.filter, t.name))),
  ])
  return {
    notes,
    comments,
    filters,
    lists: parts.inputRules.flatMap((rule) =>
      rule.kind === 'list' && rule.dropdown
        ? [{ rule, boxes: rule.areas.flatMap((area) => boxIn(sheet, area) ?? []) }]
        : [],
    ),
    drawings: parts.drawings.flatMap((drawing) => {
      if (parts.chartTab === true && isHiddenDrawing(drawing)) return []
      const frame = frameOfDrawing(drawing, metrics)
      return frame === undefined ? [] : [{ drawing, frame }]
    }),
    rowBreaks: parts.page.rowBreaks.flatMap((key) => sheet.rows.positionOf(key) ?? []),
    columnBreaks: parts.page.columnBreaks.flatMap((key) => sheet.columns.positionOf(key) ?? []),
    printAreas: parts.page.printAreas.flatMap((area) => boxIn(sheet, area) ?? []),
  }
}
export const listAt = (marks: SheetMarks, spot: Spot): InputRule | undefined =>
  marks.lists.find(({ boxes }) => boxes.some((box) => isInside(box, spot)))?.rule
