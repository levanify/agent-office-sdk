import { vendorsIn } from '../calculator/vendor-functions.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import { RowCells } from '../model/row-cells.ts'
import type { WorkbookReader } from '../model/workbook.ts'

export function vendorNote(book: WorkbookReader): string | undefined {
  const sources = new Set<string>(),
    known = new Map<FormulaShape, readonly string[]>()
  let count = 0
  const add = (its: readonly string[]): void => {
    if (its.length === 0) return
    count++
    for (const source of its) sources.add(source)
  }
  for (const sheet of book.sheets)
    for (const [row, cells] of sheet.filledRows)
      if (cells instanceof RowCells)
        cells.eachFormula((column, shape) => {
          const its = known.get(shape) ?? vendorsIn(shape.at(row, column))
          known.set(shape, its)
          add(its)
        })
      else for (const { formula } of cells.values()) if (formula !== undefined) add(vendorsIn(formula))
  return count === 0
    ? undefined
    : `${count} formulas get their numbers from ${[...sources].sort().join(', ')}. They keep the last value that Excel saved, and only Excel with that add-in can refresh it`
}
