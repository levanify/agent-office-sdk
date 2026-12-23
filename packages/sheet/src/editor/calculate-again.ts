import type { Cell } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { isOld } from './old-numbers.ts'
import { recalculate } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'

const drawsNumbers = (text: unknown): boolean => typeof text === 'string' && /\bRAND(BETWEEN|ARRAY)?\b/i.test(text)
function* cellsOf({ sheets }: WorkbookReader): Generator<Cell> {
  for (const sheet of sheets) for (const row of sheet.filledRows.values()) yield* row.values()
}
export function calculateAgain(view: SheetView): void {
  const { book } = view,
    random =
      [...cellsOf(book)].some(({ formula }) => formula?.parts.some(drawsNumbers) === true) ||
      book.names.some(({ means }) => drawsNumbers(means.text))
  if (random || book.calculation.moment !== undefined || [...cellsOf(book)].some(isOld))
    view.edit([recalculate(random)], 'Calculate again')
  else view.say('Every result is up to date')
}
