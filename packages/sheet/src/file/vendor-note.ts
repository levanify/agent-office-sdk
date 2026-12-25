import { vendorsIn } from '../calculator/vendor-functions.ts'
import type { WorkbookReader } from '../model/workbook.ts'

export function vendorNote(book: WorkbookReader): string | undefined {
  const sources = new Set<string>()
  let count = 0
  for (const sheet of book.sheets)
    for (const [, cells] of sheet.filledRows)
      for (const [, { formula }] of cells) {
        const its = formula === undefined ? [] : vendorsIn(formula)
        if (its.length === 0) continue
        count++
        for (const source of its) sources.add(source)
      }
  return count === 0
    ? undefined
    : `${count} formulas get their numbers from ${[...sources].sort().join(', ')}. They keep the last value that Excel saved, and only Excel with that add-in can refresh it`
}
