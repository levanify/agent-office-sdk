import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { SheetReader } from '../model/workbook.ts'

export function widerAreas(sheet: SheetReader): readonly Box[] {
  const { links, inputRules, formatRules } = sheet.parts,
    found: Box[] = []
  const take = (area: Area): void => {
    if (area.fromRow === area.toRow && area.fromColumn === area.toColumn) return
    const whole = boxIn(sheet, area)
    if (whole !== undefined) found.push(whole)
  }
  for (const link of links) take(link.area)
  for (const rules of [inputRules, formatRules]) for (const rule of rules) for (const area of rule.areas) take(area)
  return found
}
