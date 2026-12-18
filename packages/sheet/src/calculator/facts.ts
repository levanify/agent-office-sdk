import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { CellFacts } from '../values/desk.ts'
import { boxOfReference } from './formula-reference.ts'
import { writeFormula } from './formula-text.ts'
import { tokensOf } from './formula-tree.ts'

export function factsOf(book: WorkbookReader, sheet: SheetReader, row: number, column: number): CellFacts {
  const rowKey = sheet.rows.keyAt(row), columnKey = sheet.columns.keyAt(column), cell = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey)
  const style = book.style(cell?.style ?? 0), formula = cell?.formula, rowSize = rowKey === undefined ? undefined : sheet.rowSizes.get(rowKey), columnSize = columnKey === undefined ? undefined : sheet.columnSizes.get(columnKey)
  return {
    get formula() { return formula === undefined ? undefined : `=${writeFormula(formula, { book, sheet, row, column })}` },
    get calls() { return formula === undefined ? [] : tokensOf(formula).flatMap((t) => t.kind === 'word' && t.called ? [t.text.toUpperCase()] : []) },
    rowHidden: rowSize?.hidden !== true ? 'no' : isFiltered(sheet, row) ? 'by a filter' : 'by hand',
    format: style.numberFormat, columnWidth: columnSize?.hidden === true ? 0 : columnSize?.size ?? sheet.parts.standardWidth, locked: style.locked,
  }
}
function isFiltered(sheet: SheetReader, row: number): boolean {
  return [sheet.parts.filter, ...sheet.parts.tables.map((t) => t.filter)].some((filter) => {
    const box = filter === null || filter === undefined || filter.columns.length === 0 ? undefined : boxOfReference(sheet, { shape: 'range', area: filter.area })
    return box !== undefined && row > box.fromRow && row <= box.toRow
  })
}
