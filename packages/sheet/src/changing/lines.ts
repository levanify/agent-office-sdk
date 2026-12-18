import type { Run } from '../model/axis.ts'
import type { Area, Reference } from '../model/cell.ts'
import { columnKey, rowKey, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { areaIn, boxIn } from '../model/boxes.ts'
import { whenColumnsGo, whenRowsGo, type Follow } from './follow.ts'
import { followMargin } from './follow-margin.ts'
import { each, followFormulas, followPlaces, followStoredFormulas, type Regions } from './follow-parts.ts'
import { keepDrawings } from './geometry.ts'
import { amount } from './lasting.ts'
import type { Recording } from './recording.ts'
import { below, countOf, doomed } from './runs.ts'
import { axesNow, sheetWith } from './view.ts'

type Rows = readonly Run<'RowKey'>[]
type Columns = readonly Run<'ColumnKey'>[]
export function keysIn(runs: Rows): readonly RowKey[] { return runs.flatMap((run) => Array.from({ length: run.count }, (_, i) => rowKey(run.first + i))) }
export function columnKeysIn(runs: Columns): readonly ColumnKey[] { return runs.flatMap((run) => Array.from({ length: run.count }, (_, i) => columnKey(run.first + i))) }

function acrossSheets(to: Recording, id: SheetId, change: () => void): void {
  const own = to.sheet(id), old = axesNow(own), before = sheetWith(own, old)
  change()
  const rekeyed = (part: Reference): Reference => {
    const box = boxIn(before, part.area), area = box === undefined ? undefined : areaIn(own, box)
    return area === undefined ? part : { ...part, area }
  }
  for (const sheet of to.book.sheets) for (const [row, line] of sheet.filledRows) for (const [column, cell] of line) {
    if (cell.formula?.parts.some((p) => typeof p !== 'string' && p.lastSheet !== undefined && p.sheet === id) !== true) continue
    to.content(sheet.id, row, column, { ...cell, formula: { ...cell.formula, parts: cell.formula.parts.map((p) => (typeof p === 'string' || p.lastSheet === undefined || p.sheet !== id ? p : rekeyed(p))) } })
  }
}
function regionsOf(follow: Follow, before: SheetReader): (areas: readonly Area[]) => Regions {
  return (areas) => {
    const next = areas.flatMap((area) => { const landed = follow.concerns(area) ? follow.lands(area, 'range') : 'same'; return landed === 'gone' ? [] : [landed === 'same' ? area : landed.area] }), [was] = areas, [top] = next
    const old = was === undefined ? undefined : boxIn(before, was), from = top === undefined ? undefined : boxIn(before, top)
    return { areas: next, moved: old === undefined || from === undefined ? { rows: 0, columns: 0 } : { rows: from.fromRow - old.fromRow, columns: from.fromColumn - old.fromColumn } }
  }
}

export function insertRows(to: Recording, id: SheetId, before: RowKey, rows: Rows): void {
  const sheet = to.sheet(id), position = sheet.rows.positionOf(sheet.rows.nearest(before, 'down') ?? before) ?? 1
  keepDrawings(to, id, () => { acrossSheets(to, id, () => { to.insertRows(id, before, rows, true) }) })
  const { view } = sheet.parts
  if (position <= view.frozenRows) to.part(id, 'view', { ...view, frozenRows: amount(view.frozenRows + countOf(rows)) })
}
export function insertColumns(to: Recording, id: SheetId, before: ColumnKey, columns: Columns): void {
  const sheet = to.sheet(id), position = sheet.columns.positionOf(sheet.columns.nearest(before, 'down') ?? before) ?? 1
  keepDrawings(to, id, () => { acrossSheets(to, id, () => { to.insertColumns(id, before, columns, true) }) })
  const { view } = sheet.parts
  if (position <= view.frozenColumns) to.part(id, 'view', { ...view, frozenColumns: amount(view.frozenColumns + countOf(columns)) })
}

export function removeRows(to: Recording, id: SheetId, rows: Rows, fill: Rows): void {
  const sheet = to.sheet(id), gone = doomed(rows), old = axesNow(sheet), before = sheetWith(sheet, old), { view, page } = sheet.parts
  for (const [row, line] of sheet.filledRows) if (gone(row)) for (const column of line.keys()) to.cell(id, row, column, undefined)
  keepDrawings(to, id, () => {
    to.rowSizes(id, new Map([...sheet.rowSizes.keys()].filter(gone).map((row) => [row, undefined])))
    acrossSheets(to, id, () => { to.removeRows(id, rows, fill, false, below(sheet.rows, rows)) })
  })
  const follow = whenRowsGo(id, sheet.rows, gone), parts = { ...follow, before, regions: regionsOf(follow, before), here: (row: RowKey, column: ColumnKey) => (gone(row) ? 'gone' as const : { sheet: id, row, column }) }
  followFormulas(to, follow)
  followStoredFormulas(to, follow)
  followPlaces(to, parts)
  followMargin(to, follow)
  const frozen = keysIn(rows).filter((row) => (old.rows.positionOf(row) ?? Infinity) <= view.frozenRows).length
  if (frozen > 0) to.part(id, 'view', { ...view, frozenRows: amount(view.frozenRows - frozen) })
  if (page.rowBreaks.some(gone)) to.part(id, 'page', { ...sheet.parts.page, rowBreaks: page.rowBreaks.filter((row) => !gone(row)) })
}
export function removeColumns(to: Recording, id: SheetId, columns: Columns, fill: Columns): void {
  const sheet = to.sheet(id), gone = doomed(columns), old = axesNow(sheet), before = sheetWith(sheet, old), { view, page } = sheet.parts
  for (const [row, line] of sheet.filledRows) for (const column of line.keys()) if (gone(column)) to.cell(id, row, column, undefined)
  keepDrawings(to, id, () => {
    to.columnSizes(id, new Map([...sheet.columnSizes.keys()].filter(gone).map((column) => [column, undefined])))
    acrossSheets(to, id, () => { to.removeColumns(id, columns, fill, false, below(sheet.columns, columns)) })
  })
  const follow = whenColumnsGo(id, sheet.columns, gone), parts = { ...follow, before, regions: regionsOf(follow, before), here: (row: RowKey, column: ColumnKey) => (gone(column) ? 'gone' as const : { sheet: id, row, column }) }
  followFormulas(to, follow)
  followStoredFormulas(to, follow)
  followPlaces(to, parts)
  followMargin(to, follow)
  to.part(id, 'tables', each(sheet.parts.tables, (table) => (table.columns.some((c) => gone(c.column)) ? { ...table, columns: table.columns.filter((c) => !gone(c.column)) } : table)))
  const frozen = columnKeysIn(columns).filter((column) => (old.columns.positionOf(column) ?? Infinity) <= view.frozenColumns).length
  if (frozen > 0) to.part(id, 'view', { ...view, frozenColumns: amount(view.frozenColumns - frozen) })
  if (page.columnBreaks.some(gone)) to.part(id, 'page', { ...sheet.parts.page, columnBreaks: page.columnBreaks.filter((column) => !gone(column)) })
}
