import type { Box } from '../model/address.ts'
import { inheritedStyle, lockedCell } from '../model/inherited-style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxOfPick, type Choice } from './states/choosing.ts'

function lockedCount(book: WorkbookReader, sheet: SheetReader, box: Box): number {
  const { fromRow, toRow, fromColumn, toColumn } = box
  const height = toRow - fromRow + 1, width = toColumn - fromColumn + 1
  if (height * width <= 256) {
    let total = 0
    for (let r = fromRow; r <= toRow; r++) {
      const row = sheet.rows.keyAt(r)
      if (row === undefined) continue
      for (let c = fromColumn; c <= toColumn; c++) {
        const column = sheet.columns.keyAt(c)
        if (column !== undefined && lockedCell(book, sheet, row, column)) total++
      }
    }
    return total
  }
  const locked = (style: number): number => book.style(style).locked ? 1 : 0
  const usual = locked(0)
  let perRow = width * usual
  for (const [key, size] of sheet.columnSizes) {
    const c = sheet.columns.positionOf(key)
    if (c !== undefined && c >= fromColumn && c <= toColumn && size.style !== undefined) perRow += locked(size.style) - usual
  }
  let total = height * perRow
  for (const [key, size] of sheet.rowSizes) {
    const r = sheet.rows.positionOf(key)
    if (r !== undefined && r >= fromRow && r <= toRow && size.style !== undefined) total += width * locked(size.style) - perRow
  }
  for (const [row, cells] of sheet.filledRows) {
    const r = sheet.rows.positionOf(row)
    if (r === undefined || r < fromRow || r > toRow) continue
    for (const [column, cell] of cells) {
      const c = sheet.columns.positionOf(column)
      if (c !== undefined && c >= fromColumn && c <= toColumn) total += locked(cell.style) - locked(inheritedStyle(sheet, row, column))
    }
  }
  return total
}

export function whySelection(book: WorkbookReader, sheet: SheetReader, choice: Choice): string | undefined {
  const { protection } = sheet.parts
  if (protection === null) return undefined
  const locked = protection.allowed.includes('selectLockedCells'), open = protection.allowed.includes('selectUnlockedCells')
  if (locked && open) return undefined
  if (!locked && !open) return 'Cell selection is disabled on this sheet'
  for (const pick of choice.picks) {
    const box = boxOfPick(pick), count = lockedCount(book, sheet, box)
    if (!locked && count > 0) return 'This sheet allows selection of unlocked cells only'
    if (!open && count < (box.toRow - box.fromRow + 1) * (box.toColumn - box.fromColumn + 1)) return 'This sheet allows selection of locked cells only'
  }
  return undefined
}
