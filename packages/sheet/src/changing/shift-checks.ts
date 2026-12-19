import { placeFrom, type NonEmpty, type Touch } from '@office/core'
import type { Box } from '../model/address.ts'
import { boxIn, contains, crosses, shifted } from '../model/boxes.ts'
import type { SheetId } from '../model/ids.ts'
import { placeOfCell } from '../model/place.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { whyNotShift } from './holds-positions.ts'
import { heldOn, overwritten, whyTogether, type Held } from './kept-apart.ts'
import { pivotBoxes } from './pivots.ts'
import { moveWay, shiftWay, staysWhole, type Side, type Way } from './shift-cells.ts'
import { blocksOf, type ShiftReason } from './splitting.ts'
import { reachOf } from './reach-of-formulas.ts'
import { edgesMoved } from './table-growth.ts'
import { Touches } from './touching.ts'
import { nameOf, type WhyNot } from './writing.ts'

const reason = (message: string): WhyNot<'would_split'> => ({ reason: 'would_split', message })
function whyCut(sheet: SheetReader, way: Way): WhyNot<'would_split'> | undefined {
  const near = (box: Box): boolean => crosses(box, way.reach)
  for (const { box, kind } of blocksOf(sheet)) if (near(box) && !staysWhole(way, box)) return reason(`This would split ${kind === 'array' ? 'the array formula' : 'the sensitivity table'} in ${nameOf(sheet, box)}. Include all of it, or none`)
  for (const merge of sheet.parts.merges) { const box = boxIn(sheet, merge); if (box !== undefined && near(box) && !staysWhole(way, box)) return reason(`This would split the merged cell ${nameOf(sheet, box)}. Split it first with mergeCells, or include all of it`) }
  return undefined
}
export function usedBox({ used }: SheetReader): Box { return { fromRow: 1, fromColumn: 1, toRow: Math.max(1, used.rows), toColumn: Math.max(1, used.columns) } }
const filled = (sheet: SheetReader, box: Box): boolean => {
  const last = Math.min(box.toRow, sheet.used.rows)
  for (let at = box.fromRow; at <= last; at++) {
    const key = sheet.rows.keyAt(at)
    for (const [column, cell] of key === undefined ? [] : sheet.cellsIn(key) ?? []) { const c = sheet.columns.positionOf(column) ?? 0; if (c >= box.fromColumn && c <= box.toColumn && (cell.typed !== null || cell.formula !== undefined)) return true }
  }
  return false
}
export function whyNotShiftCells(book: WorkbookReader, sheet: SheetReader, hole: Box, side: Side): WhyNot<ShiftReason> | undefined {
  const way = shiftWay(hole, side), { reach } = way, pivot = pivotBoxes(book, sheet).find((box) => crosses(box, reach)), down = side === 'down' || side === 'up'
  const stopped = whyNotShift(book) ?? whyCut(sheet, way)
  if (stopped !== undefined) return stopped
  if (sheet.parts.protection !== null) return { reason: 'not_allowed', message: `The sheet ${sheet.name} is protected. Excel moves no cells there. Take the protection off with protectSheet first` }
  if (pivot !== undefined) return { reason: 'pivot', message: `${nameOf(sheet, pivot)} is a pivot table, which only Excel can change` }
  if (side === 'down' && filled(sheet, { ...reach, fromRow: reach.toRow - (hole.toRow - hole.fromRow) }) || side === 'right' && filled(sheet, { ...reach, fromColumn: reach.toColumn - (hole.toColumn - hole.fromColumn) })) return { reason: 'falls_off', message: 'Content would fall off the end of the sheet' }
  for (const { table, box } of tableBoxes(sheet)) {
    if (!crosses(box, reach) || staysWhole(way, box)) continue
    const fits = down && hole.fromColumn <= box.fromColumn && hole.toColumn >= box.toColumn && (side === 'up' ? hole.fromRow : hole.fromRow - 1) >= box.fromRow + (side === 'up' && table.headings ? 1 : 0) && !(side === 'up' && hole.toRow >= box.toRow && hole.fromRow <= box.fromRow + 1)
    if (!fits) return reason(`This would split the table ${table.name}. Use insertRows or deleteRows, or choose cells that cover its whole width`)
  }
  return undefined
}
export function whyNotMoveCells(book: WorkbookReader, from: SheetReader, to: SheetReader, source: Box, way: Way, target: Box): WhyNot<ShiftReason | 'in_the_way'> | undefined {
  const stopped = whyNotShift(book) ?? whyCut(from, way) ?? (from === to ? undefined : partlyCovered(to, target)), pivot = [...pivotBoxes(book, from).filter((b) => crosses(b, source)), ...pivotBoxes(book, to).filter((b) => crosses(b, target))]
  if (stopped !== undefined) return stopped
  if (pivot.length > 0) return { reason: 'pivot', message: 'A pivot table is in the way, and only Excel can change it' }
  for (const { table, box } of tableBoxes(from)) if (crosses(box, source) && !contains(source, box) && (table.headings && crosses(source, { ...box, toRow: box.fromRow }) || from !== to && contains(source, box))) return reason(`This would split the table ${table.name}. Include all of it`)
  for (const { table, box } of tableBoxes(from)) if (contains(source, box) && from !== to) return reason(`The table ${table.name} cannot move to another sheet here. Copy its cells there, and make a table of them with setTable`)
  for (const { table, box } of tableBoxes(to)) if (crosses(box, target) && !(from === to && contains(source, box)) && (table.headings && crosses(target, { ...box, toRow: box.fromRow }))) return reason(`This would write over the headings of the table ${table.name}`)
  const rows = target.fromRow - source.fromRow, columns = target.fromColumn - source.fromColumn, moving = (h: Held): boolean => contains(source, h.box)
  return whyTogether(to, heldOn(from).filter((h) => moving(h) && (from === to || h.kind !== 'filter')).map((h) => ({ ...h, box: shifted(h.box, rows, columns) })), overwritten(heldOn(to).filter((h) => from !== to || !moving(h)), target))
}
function partlyCovered(sheet: SheetReader, target: Box): WhyNot<'would_split'> | undefined {
  const cut = [...blocksOf(sheet).map((b) => b.box), ...sheet.parts.merges.flatMap((m) => boxIn(sheet, m) ?? [])].find((box) => crosses(box, target) && !contains(target, box))
  return cut === undefined ? undefined : reason(`This would cover part of ${nameOf(sheet, cut)}, which belongs together. Cover all of it, or none`)
}
export function shiftTouches(book: WorkbookReader, id: SheetId, hole: Box, side: Side): NonEmpty<Touch> {
  const sheet = book.sheet(id), touches = new Touches(book)
  if (sheet === undefined) return [{ uses: placeFrom(id), what: 'existence' }]
  const { reach, range } = shiftWay(hole, side)
  touches.boxes(sheet, edgesMoved(sheet, (box) => range(box, 'range'), true), 'uses', 'content')
  for (const way of ['writes', 'uses'] as const) touches.boxes(sheet, [reach], way, 'existence')
  touches.edges(sheet, reach, 'writes')
  touches.cuts(sheet, reach)
  if (side === 'up' || side === 'left') touches.closed(sheet, hole, side === 'up' ? 'rows' : 'columns')
  if (side === 'up' || side === 'left') for (const total of reachOf(book).totalsOver(sheet.id, [hole])) touches.joins(placeOfCell(total.sheet, total.row, total.column))
  return touches.done({ writes: placeFrom(id), what: 'existence' })
}
export function moveTouches(book: WorkbookReader, from: SheetReader, to: SheetReader, source: Box, rows: number, columns: number): NonEmpty<Touch> {
  const touches = new Touches(book), target = shifted(source, rows, columns)
  for (const how of ['writes', 'uses'] as const) { touches.boxes(from, [source], how, 'existence'); touches.boxes(to, [target], how, 'existence') }
  touches.cuts(from, source)
  touches.cuts(to, target)
  const elsewhere = from.id !== to.id, way = moveWay(source, rows, columns, elsewhere)
  touches.boxes(to, edgesMoved(from, elsewhere ? way.whole : (box) => way.range(box, 'range'), !elsewhere), 'uses', 'content')
  for (const total of [...reachOf(book).totalsOver(from.id, [source]), ...reachOf(book).totalsOver(to.id, [target])]) touches.joins(placeOfCell(total.sheet, total.row, total.column))
  return touches.done({ writes: placeFrom(from.id), what: 'existence' })
}
