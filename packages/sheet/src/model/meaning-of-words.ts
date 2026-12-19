import type { Box } from './address.ts'
import { crosses } from './boxes.ts'
import type { Scalar } from './cell.ts'
import { mostColumns } from './ids.ts'
import { blockAt, coveredBy, isRemark, namesUnit, reach, type SheetLayout } from './meaning.ts'
import type { SheetReader } from './workbook.ts'

export const isWord = (value: Scalar): boolean => typeof value === 'string' || typeof value === 'number' && Number.isInteger(value) && value >= 1900 && value <= 2100
export function meaningOf(sheet: SheetReader, layout: SheetLayout, row: number, column: number, words: readonly Scalar[]): readonly Box[] {
  const found: Box[] = [], block = blockAt(layout, row)
  if (words.some((w) => typeof w === 'string' && namesUnit(w)) && !isRemark(sheet, layout, row, column)) { const { from, to } = coveredBy(layout, row); found.push({ fromRow: from, toRow: to, fromColumn: 1, toColumn: mostColumns }) }
  if (block !== undefined && row <= block.headings) found.push({ fromRow: block.top, toRow: reach(block), fromColumn: column, toColumn: column })
  else if (words.some((w) => typeof w === 'string')) found.push({ fromRow: row, toRow: row, fromColumn: 1, toColumn: mostColumns })
  return found.filter((box) => !found.some((other) => other !== box && crosses(other, box) && other.fromRow <= box.fromRow && other.toRow >= box.toRow && other.fromColumn <= box.fromColumn && other.toColumn >= box.toColumn))
}
