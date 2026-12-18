import type { SheetArea } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import type { Range } from '../values/value.ts'
import { calculatorOf, type PlacedCell } from './calculate.ts'
import type { CellNode } from './cell-node.ts'
import { passesErrorsOn } from './error-flow.ts'
import { areaOfBox } from './formula-reference.ts'
import type { Workings } from './workings.ts'

const placeOf = ({ at }: CellNode): PlacedCell => ({ sheet: at.sheetId, row: at.rowKey, column: at.columnKey })
const areaOf = ({ cells }: Workings, range: Range): readonly SheetArea[] => {
  const sheet = cells.sheet(range.sheet), area = sheet === undefined ? undefined : areaOfBox(sheet, range)
  return sheet === undefined || area === undefined ? [] : [{ sheet: sheet.id, area }]
}
const workingsOf = (book: WorkbookReader): Workings => {
  const calculator = calculatorOf(book)
  if (calculator === undefined) throw new Error('This workbook is not being calculated. Call startCalculating when it opens')
  return calculator.workings
}
export function precedents(book: WorkbookReader, sheet: SheetId, row: RowKey, column: ColumnKey): readonly SheetArea[] {
  const workings = workingsOf(book), node = workings.cells.keyed(sheet, row, column, false)
  if (node === undefined) return []
  const seen = new Set<string>()
  return workings.reads.inputs(node).filter((r) => { const key = `${r.sheet}/${r.fromRow}/${r.fromColumn}/${r.toRow}/${r.toColumn}`, fresh = !seen.has(key); seen.add(key); return fresh }).flatMap((r) => areaOf(workings, r))
}
export function dependents(book: WorkbookReader, sheet: SheetId, row: RowKey, column: ColumnKey): readonly PlacedCell[] {
  const { cells, ripple } = workingsOf(book), node = cells.keyed(sheet, row, column, false)
  return node === undefined ? [...usersOfEmpty(book, sheet, row, column)] : ripple.next(node).filter((n) => n.calculates).map(placeOf)
}
function usersOfEmpty(book: WorkbookReader, sheet: SheetId, row: RowKey, column: ColumnKey): readonly PlacedCell[] {
  const { cells, ripple } = workingsOf(book), number = cells.numberOf(sheet), on = number === undefined ? undefined : cells.sheet(number), r = on?.rows.positionOf(row), c = on?.columns.positionOf(column)
  return number === undefined || r === undefined || c === undefined ? [] : ripple.overlooking(number, r, c).map(placeOf)
}
export function couldSwallow(book: WorkbookReader, changed: readonly PlacedCell[]): readonly PlacedCell[] {
  const { cells, ripple } = workingsOf(book), seeds = changed.flatMap((c) => cells.keyed(c.sheet, c.row, c.column, false) ?? []), first = new Set(seeds), found: PlacedCell[] = []
  ripple.from(seeds, (node) => {
    const formula = first.has(node) ? undefined : cells.cellOf(node)?.formula
    if (formula !== undefined && !passesErrorsOn(formula, book, node.at.sheetId)) found.push(placeOf(node))
  })
  return found
}
