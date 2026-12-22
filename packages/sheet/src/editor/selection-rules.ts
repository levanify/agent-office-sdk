import { whyCellSelection } from '../model/selection-policy.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxOfPick, type Choice } from './states/choosing.ts'

export function whySelection(book: WorkbookReader, sheet: SheetReader, choice: Choice): string | undefined {
  if (sheet.parts.protection === null) return undefined
  for (const pick of choice.picks) {
    const why = whyCellSelection(book, sheet, boxOfPick(pick))
    if (why !== undefined) return why
  }
  return undefined
}
