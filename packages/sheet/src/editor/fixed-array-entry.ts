import { writeBox } from '../model/address.ts'
import { fixedArrayBox } from '../model/fixed-array.ts'
import { hidesFormula } from '../model/hidden-formula.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { styleAt, wordsOfCell } from './cell-words.ts'
import { boxOfPick, isOneCell, type Choice } from './states/choosing.ts'
export function fixedArrayEntry(
  book: WorkbookReader,
  sheet: SheetReader,
  choice: Choice,
): { readonly range: string; readonly formula: string } | undefined {
  if (choice.picks.length !== 1 || choice.picks[0].whole !== 'cells') return undefined
  const { active } = choice,
    row = sheet.rows.keyAt(active.row),
    column = sheet.columns.keyAt(active.column)
  if (row === undefined || column === undefined) return undefined
  const box = fixedArrayBox(sheet, sheet.cell(row, column))
  if (box === undefined) return undefined
  const range = writeBox(box)
  if (!isOneCell(choice) && range !== writeBox(boxOfPick(choice.picks[0]))) return undefined
  const origin = { row: box.fromRow, column: box.fromColumn }
  if (hidesFormula(book, sheet, styleAt(sheet, origin)) || hidesFormula(book, sheet, styleAt(sheet, active)))
    return undefined
  return { range, formula: wordsOfCell(book, sheet, origin) }
}
