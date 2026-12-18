import type { Box } from './address.ts'
import { boxIn } from './boxes.ts'
import type { Table } from './sheet-parts.ts'
import type { SheetReader } from './workbook.ts'

export interface TableBox { readonly table: Table; readonly box: Box; readonly firstData: number; readonly lastData: number }
export function tableBox(sheet: SheetReader, table: Table): TableBox | undefined {
  const box = boxIn(sheet, table.area)
  return box === undefined ? undefined : { table, box, firstData: box.fromRow + (table.headings ? 1 : 0), lastData: box.toRow - (table.totals ? 1 : 0) }
}
export const tableBoxes = (sheet: SheetReader): readonly TableBox[] => sheet.parts.tables.flatMap((table) => tableBox(sheet, table) ?? [])
export function uniqueName(wanted: string, taken: readonly string[]): string {
  const used = new Set(taken.map((t) => t.toLowerCase()))
  if (!used.has(wanted.toLowerCase())) return wanted
  for (let n = 2; ; n++) if (!used.has(`${wanted}${n}`.toLowerCase())) return `${wanted}${n}`
}
export function freeHeading(taken: readonly string[]): string {
  const used = new Set(taken.map((t) => t.toLowerCase()))
  for (let n = 1; ; n++) if (!used.has(`column${n}`)) return `Column${n}`
}
