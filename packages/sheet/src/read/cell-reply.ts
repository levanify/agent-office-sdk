import { boxIn } from '../model/boxes.ts'
import type { CellReply } from '@office/core'
import { formatNumber } from '@office/draw'
import { writeFormula } from '../calculator/formula-text.ts'
import { shownValue, type Cell, type Result, type Scalar } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export interface Spot { readonly sheet: SheetReader; readonly row: number; readonly column: number }
export function cellAt({ sheet, row, column }: Spot): Cell | undefined {
  const r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column)
  return r === undefined || c === undefined ? undefined : sheet.cell(r, c)
}
export const textOf = (book: WorkbookReader, value: Scalar, cell: Cell): string => (value === null ? '' : typeof value === 'object' ? value.error : formatNumber(value, book.style(cell.style).numberFormat, { date1904: book.calculation.date1904 }).text)
export const shownText = (book: WorkbookReader, cell: Cell | undefined): string => (cell === undefined ? '' : textOf(book, shownValue(cell), cell))
export const formulaText = (book: WorkbookReader, { sheet, row, column }: Spot, cell: Cell): string | undefined => (cell.formula === undefined ? undefined : `=${writeFormula(cell.formula, { book, sheet, row, column })}`)
const said = (value: Scalar): Pick<CellReply, 'value' | 'error'> => (value !== null && typeof value === 'object' ? { error: value.error } : { value })
const last = (value: Scalar): Pick<CellReply, 'lastKnown'> => ({ lastKnown: value !== null && typeof value === 'object' ? value.error : value })
function resultReply(result: Result | undefined): CellReply {
  switch (result?.state) {
    case undefined: case 'missing': return { state: 'missing' }
    case 'calculated': case 'saved': return { state: result.state, ...said(result.value) }
    case 'may_be_old': case 'out_of_date': return { state: result.state, ...last(result.lastKnown) }
  }
}
export function cellReply(book: WorkbookReader, spot: Spot, cell = cellAt(spot)): CellReply {
  const reply = valueOfCell(book, spot, cell)
  for (const rule of spot.sheet.parts.inputRules) if (rule.checkbox !== undefined && rule.areas.some((area) => {
    const box = boxIn(spot.sheet, area)
    return box !== undefined && spot.row >= box.fromRow && spot.row <= box.toRow && spot.column >= box.fromColumn && spot.column <= box.toColumn
  })) return { ...reply, checkbox: { ...rule.checkbox, on: typeof reply.value === 'string' && reply.value.toLowerCase() === rule.checkbox.checked.toLowerCase() } }
  return reply
}
function valueOfCell(book: WorkbookReader, spot: Spot, cell: Cell | undefined): CellReply {
  if (cell === undefined || cell.formula === undefined && cell.spilledFrom === undefined && cell.typed === null) return { state: 'empty' }
  const formula = formulaText(book, spot, cell), reply: CellReply = formula === undefined && cell.spilledFrom === undefined ? { state: 'typed', ...said(cell.typed) } : resultReply(cell.result), value = shownValue(cell), shown = typeof value === 'number' ? shownText(book, cell) : undefined, plain = typeof value === 'number' ? String(value) : undefined
  return { ...reply, ...cell.rich === undefined ? {} : { runs: [...cell.rich] }, ...(shown === undefined || shown === plain || reply.state === 'missing' ? {} : { shown }), ...(formula === undefined ? {} : { formula }) }
}
