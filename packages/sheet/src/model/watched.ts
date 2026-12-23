import { boxIn } from './boxes.ts'
import type { Area } from './cell.ts'
import type { SheetReader } from './workbook.ts'
export const maximumWatches = 1024
export function watched(sheet: SheetReader, row: number, column: number): boolean {
  const list = sheet.parts.view.watches
  if (list === undefined) return false
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column)
  return list.some((item) => item.fromRow === r && item.fromColumn === c)
}
export const sameWatch = (a: Area, b: Area): boolean => a.fromRow === b.fromRow && a.fromColumn === b.fromColumn
export function watchSpots(sheet: SheetReader) {
  return (sheet.parts.view.watches ?? []).flatMap((area) => {
    const box = boxIn(sheet, area)
    return box === undefined ? [] : [{ row: box.fromRow, column: box.fromColumn }]
  })
}
