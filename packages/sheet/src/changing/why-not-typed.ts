import { boxIn, contains } from '../model/boxes.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { whyNotWrite, type Spot, type WriteReason } from './writing.ts'

const inTheFullEditor = 'Change it in the full editor'
const inPlainWords: Readonly<Record<WriteReason, string>> = {
  deleted: 'This cell is not there any more', not_allowed: 'This sheet is protected, so this cell cannot be changed',
  part_of_array: `This cell belongs to a formula that fills several cells. ${inTheFullEditor}`, part_of_sensitivity: `This cell belongs to a sensitivity table. ${inTheFullEditor}`,
  covered: 'This cell lies under a merged cell', pivot: 'This cell is inside a pivot table, which only Excel can change', linked: `This number comes from another file, or names its source. ${inTheFullEditor}`,
}
export type WhyNotTyped = (sheet: SheetReader, spots: readonly Spot[]) => (spot: Spot) => string | undefined
export const whyNotTyped = (book: WorkbookReader): WhyNotTyped => (sheet, spots) => {
  const rules = sheet.parts.inputRules.flatMap((rule) => rule.areas.flatMap((area) => boxIn(sheet, area) ?? [])), isFree = whyNotWrite(book, sheet.id, spots) === undefined
  return (spot) => {
    const no = isFree ? undefined : whyNotWrite(book, sheet.id, [spot]), row = sheet.rows.positionOf(spot.row), column = sheet.columns.positionOf(spot.column)
    if (no !== undefined) return inPlainWords[no.reason]
    if (sheet.cell(spot.row, spot.column)?.spilledFrom !== undefined) return inPlainWords.part_of_array
    return row !== undefined && column !== undefined && rules.some((box) => contains(box, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })) ? `This cell only takes certain values. ${inTheFullEditor}` : undefined
  }
}
