import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { CellFacts } from '../values/desk.ts'
import { writeFormula } from './formula-text.ts'
import { tokensOf } from './formula-tree.ts'

const total = /^(?:.*[^A-Z0-9_.])?(?:SUBTOTAL|AGGREGATE)(?![A-Z0-9_.])/is
export function factsOf(book: WorkbookReader, sheet: SheetReader, row: number, column: number): CellFacts {
  const rowKey = sheet.rows.keyAt(row), columnKey = sheet.columns.keyAt(column), cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey), formula = cell?.formula
  return {
    get formula() { return formula === undefined ? undefined : `=${writeFormula(formula, { book, sheet, row, column })}` },
    get isTotal() { return formula?.parts.some((p) => typeof p === 'string' && total.test(p)) === true && tokensOf(formula).some((t) => t.kind === 'word' && t.called && total.test(t.text)) },
    get rowHidden() { const size = rowKey === undefined ? undefined : sheet.rowSizes.get(rowKey); return size?.hidden !== true ? 'no' : size.filtered === true ? 'by a filter' : 'by hand' },
    get format() { return book.style(cell?.style ?? 0).numberFormat },
    get locked() { return book.style(cell?.style ?? 0).locked },
    get columnWidth() { const size = columnKey === undefined ? undefined : sheet.columnSizes.get(columnKey); return size?.hidden === true ? 0 : size?.size ?? sheet.parts.standardWidth },
  }
}
