import type { RawEdit } from '@office/core'
import { quotedSheet, readSpot, writeBox, type Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue } from '../model/cell.ts'
import { regionAround } from './moves.ts'
import { changeDigits } from './more-digits.ts'
import { withinUsed } from './ground.ts'
import { deleteCells, deleteColumns, deleteRows, fillCells, insertCells, insertColumns, insertRows, setFilter, setGroup, setHidden, setSheetView, setStyle, sort, type StyleChange } from './raw-edits.ts'
import { boxOfPick, currentPick, isInside, isOneCell, type Pick } from './states/choosing.ts'
import { inkSaid } from './rule-ink.ts'
import type { SheetView } from './sheet-view.ts'

export const addressesOf = (view: SheetView): readonly string[] => view.state.choice.picks.map((pick) => view.addressOf(pick))
export const addressOfBox = (view: SheetView, box: Box, whole: 'cells' | 'rows' | 'columns' = 'cells'): string => `${quotedSheet(view.sheet.name)}!${writeBox(box, whole)}`
const linesOf = (view: SheetView, of: 'rows' | 'columns'): readonly string[] => view.state.choice.picks.map((pick) => addressOfBox(view, boxOfPick(pick), of))
const count = (box: Box, of: 'rows' | 'columns'): number => (of === 'rows' ? box.toRow - box.fromRow : box.toColumn - box.fromColumn) + 1

export const restyle = (view: SheetView, style: StyleChange, says: string): void => { view.edit(addressesOf(view).map((range) => setStyle(range, style)), says) }
export const recolour = (view: SheetView, of: 'font' | 'fill', colour: string | null): void => { const ink = colour === null ? null : inkSaid(view.book, colour); restyle(view, of === 'fill' ? { fill: ink } : { font: { colour: ink } }, of === 'fill' ? 'Fill colour' : 'Text colour') }
export const refont = (view: SheetView, font: StyleChange, says: string): void => { restyle(view, { font }, says) }
export function digits(view: SheetView, by: 1 | -1): void {
  const { style, cell } = view.look, value = shownValue(cell)
  restyle(view, { numberFormat: changeDigits(style.numberFormat, by, typeof value === 'number' ? String(value) : '') }, by > 0 ? 'Show more digits' : 'Show fewer digits')
}
export function moveLines(view: SheetView, of: 'rows' | 'columns', direction: 1 | -1): void {
  const choice = view.state.choice
  if (choice.picks.length !== 1) { view.say('Select one continuous range to move'); return }
  const box = boxOfPick(currentPick(choice)), rows = of === 'rows'
  const start = rows ? box.fromRow : box.fromColumn, end = rows ? box.toRow : box.toColumn
  const before = direction === 1 ? end + 2 : start - 1
  if (before < 1 || before > view.sheet[of].length) { view.say('This move reaches the edge of the sheet'); return }
  const dest = rows ? { ...box, fromRow: before, toRow: before } : { ...box, fromColumn: before, toColumn: before }
  view.edit([{ edit: 'moveAxes', range: addressOfBox(view, box, of), before: addressOfBox(view, dest, of) }], 'Move ' + of)
}
export function insertLines(view: SheetView, of: 'rows' | 'columns'): void {
  const edits = [...view.state.choice.picks].map(boxOfPick).sort((a, b) => (of === 'rows' ? b.fromRow - a.fromRow : b.fromColumn - a.fromColumn)).map((box): RawEdit => (of === 'rows' ? insertRows(addressOfBox(view, { ...box, toRow: box.fromRow }, 'rows'), count(box, of)) : insertColumns(addressOfBox(view, { ...box, toColumn: box.fromColumn }, 'columns'), count(box, of))))
  view.edit(edits, of === 'rows' ? 'Insert rows' : 'Insert columns')
}
export const deleteLines = (view: SheetView, of: 'rows' | 'columns'): void => { view.edit([of === 'rows' ? deleteRows(linesOf(view, of)) : deleteColumns(linesOf(view, of))], of === 'rows' ? 'Delete rows' : 'Delete columns') }
export function insertHere(view: SheetView, shift: 'down' | 'right'): void {
  const pick = currentPick(view.state.choice)
  if (pick.whole === 'rows' || pick.whole === 'columns') insertLines(view, pick.whole)
  else view.edit([insertCells(view.addressOf(pick), shift)], 'Insert cells')
}
export function deleteHere(view: SheetView, shift: 'up' | 'left'): void {
  const pick = currentPick(view.state.choice)
  if (pick.whole === 'rows' || pick.whole === 'columns') deleteLines(view, pick.whole)
  else view.edit([deleteCells(view.addressOf(pick), shift)], 'Delete cells')
}
function pastHidden(from: number, step: 1 | -1, last: number, shown: (line: number) => boolean): number {
  let line = from
  while (line + step >= 1 && line + step <= last && !shown(line + step)) line += step
  return line
}
export function showLines(view: SheetView, of: 'rows' | 'columns', hidden: boolean): void {
  const { ground } = view, widened = view.state.choice.picks.map(boxOfPick).map((box) => {
    if (hidden) return box
    if (of === 'rows') return { ...box, fromRow: pastHidden(box.fromRow, -1, ground.rows, ground.shownRow), toRow: pastHidden(box.toRow, 1, ground.rows, ground.shownRow) }
    return { ...box, fromColumn: pastHidden(box.fromColumn, -1, ground.columns, ground.shownColumn), toColumn: pastHidden(box.toColumn, 1, ground.columns, ground.shownColumn) }
  })
  view.edit(widened.map((box) => setHidden(of, addressOfBox(view, box, of), hidden)), `${hidden ? 'Hide' : 'Show'} ${of}`)
}
export function groupLines(view: SheetView, of: 'rows' | 'columns', by: 1 | -1): void {
  const { sheet } = view, edits = view.state.choice.picks.map(boxOfPick).map((box) => {
    const row = sheet.rows.keyAt(box.fromRow), column = sheet.columns.keyAt(box.fromColumn), level = (of === 'rows' ? (row === undefined ? undefined : sheet.rowSizes.get(row)?.level) : column === undefined ? undefined : sheet.columnSizes.get(column)?.level) ?? 0
    return setGroup(of, addressOfBox(view, box, of), { level: Math.max(0, level + by) })
  })
  view.edit(edits, by > 0 ? `Group ${of}` : `Ungroup ${of}`)
}
export function fillFrom(view: SheetView, way: 'down' | 'right'): void {
  const pick = currentPick(view.state.choice), box = boxOfPick(pick), one = way === 'down' ? box.fromRow === box.toRow : box.fromColumn === box.toColumn
  const whole = one ? (way === 'down' ? { ...box, fromRow: Math.max(1, box.fromRow - 1) } : { ...box, fromColumn: Math.max(1, box.fromColumn - 1) }) : box
  if (one && (way === 'down' ? box.fromRow : box.fromColumn) === 1) return
  view.edit([fillCells(addressOfBox(view, whole), way, 'copy', 1)], way === 'down' ? 'Fill down' : 'Fill right', { lands: view.state.choice })
}
export function freeze(view: SheetView, at: { readonly rows: number; readonly columns: number }): void { view.edit([setSheetView(view.sheet.name, { frozenRows: at.rows, frozenColumns: at.columns })], at.rows === 0 && at.columns === 0 ? 'Unfreeze panes' : 'Freeze panes') }
export function dataBox(view: SheetView): Box { return isOneCell(view.state.choice) ? regionAround(view.ground, view.state.choice.active) : withinUsed(view.ground, boxOfPick(currentPick(view.state.choice))) }
export function hasHeadings(view: SheetView, box: Box): boolean {
  if (box.fromRow === box.toRow) return false
  let texts = 0, differs = 0
  for (let column = box.fromColumn; column <= box.toColumn; column++) {
    const top = shownValue(view.ground.cellAt(box.fromRow, column)), below = shownValue(view.ground.cellAt(box.fromRow + 1, column))
    if (typeof top === 'string' && top !== '') { texts++; if (typeof below !== 'string') differs++ } else if (top !== null && top !== '') return false
  }
  return texts > 0 && differs > 0
}
export function sortBy(view: SheetView, way: 'up' | 'down'): void {
  const box = dataBox(view), { active } = view.state.choice, headings = hasHeadings(view, box)
  view.edit([sort(addressOfBox(view, box), [{ column: writeBox({ fromRow: 1, toRow: 1, fromColumn: active.column, toColumn: active.column }, 'columns').split(':')[0] ?? 'A', descending: way === 'down' }], headings)], way === 'up' ? 'Sort from small to large' : 'Sort from large to small')
}
export function toggleFilter(view: SheetView): void {
  const { active } = view.state.choice, { parts } = view.sheet, table = parts.tables.find((t) => { const box = boxIn(view.sheet, t.area); return box !== undefined && isInside(box, active) }), filter = table === undefined ? parts.filter : table.filter, old = filter === null || filter === undefined ? undefined : boxIn(view.sheet, filter.area)
  if (old === undefined) view.edit([setFilter(table?.name ?? addressOfBox(view, dataBox(view)), [])], 'Add a filter'); else view.edit([setFilter(table?.name ?? addressOfBox(view, old), null)], 'Remove the filter')
}
export function sumHere(view: SheetView): string | undefined {
  const { active } = view.state.choice, { ground } = view, number = (row: number, column: number): boolean => typeof shownValue(ground.cellAt(row, column)) === 'number'
  let top = active.row - 1
  if (top >= 1 && number(top, active.column)) { while (top > 1 && number(top - 1, active.column)) top--; return `=SUM(${writeBox({ fromRow: top, toRow: active.row - 1, fromColumn: active.column, toColumn: active.column })})` }
  let left = active.column - 1
  if (left >= 1 && number(active.row, left)) { while (left > 1 && number(active.row, left - 1)) left--; return `=SUM(${writeBox({ fromRow: active.row, toRow: active.row, fromColumn: left, toColumn: active.column - 1 })})` }
  return undefined
}
export function quickTotals(view: SheetView): readonly RawEdit[] {
  const pick: Pick = currentPick(view.state.choice), box = boxOfPick(pick)
  if (isOneCell(view.state.choice) || pick.whole !== 'cells') return []
  const tall = box.toRow > box.fromRow, line = tall ? { ...box, fromRow: box.toRow + 1, toRow: box.toRow + 1 } : { ...box, fromColumn: box.toColumn + 1, toColumn: box.toColumn + 1 }, last = tall ? box.toRow : box.toColumn
  const empty = tall && Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i) => box.fromColumn + i).every((c) => !view.ground.filled(last, c)), at = empty ? { ...box, fromRow: box.toRow, toRow: box.toRow } : line, source = empty ? { ...box, toRow: box.toRow - 1 } : box
  const formulas = tall ? [Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, i) => `=SUM(${writeBox({ ...source, fromColumn: box.fromColumn + i, toColumn: box.fromColumn + i })})`)] : Array.from({ length: box.toRow - box.fromRow + 1 }, (_, i) => [`=SUM(${writeBox({ ...source, fromRow: box.fromRow + i, toRow: box.fromRow + i })})`])
  return [{ edit: 'setCells', at: addressOfBox(view, { fromRow: at.fromRow, toRow: at.fromRow, fromColumn: at.fromColumn, toColumn: at.fromColumn }), values: formulas }]
}
export const withSheet = (view: SheetView, text: string): string => { const plain = text.trim().replaceAll('$', ''); return readSpot(plain)?.sheet === undefined ? `${quotedSheet(view.sheet.name)}!${plain}` : plain }
export const placeSaid = (view: SheetView, text: string): string => (view.book.names.some((n) => n.name.toLowerCase() === text.toLowerCase()) ? text : withSheet(view, text))
