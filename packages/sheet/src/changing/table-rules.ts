import { boxIn } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import type { Table } from '../model/sheet-parts.ts'
import { tableBox } from '../model/table-area.ts'
import type { SheetReader } from '../model/workbook.ts'
import { whyProtected } from './writing.ts'

export function formatsAfterGrowth(sheet: SheetReader, table: Table, taken: readonly Box[]) {
  const rules = sheet.parts.formatRules
  const affected: Box[] = []
  if (
    rules.length === 0 ||
    taken.length === 0 ||
    whyProtected(sheet, 'formatCells', 'extending conditional formats') !== undefined
  )
    return { rules, affected }
  const body = tableBox(sheet, table)
  if (body === undefined || table.totals) return { rules, affected }
  const through = taken.reduce((row, line) => Math.max(row, line.toRow), body.lastData)
  const last = sheet.rows.keyAt(through)
  if (last === undefined || through === body.lastData) return { rules, affected }
  const extended = rules.map((rule) => {
    const before = affected.length
    const areas = rule.areas.map((area) => {
      const box = boxIn(sheet, area)
      if (
        box === undefined ||
        box.fromRow !== body.firstData ||
        box.toRow !== body.lastData ||
        box.fromColumn < body.box.fromColumn ||
        box.toColumn > body.box.toColumn
      )
        return area
      affected.push({ ...box, toRow: through })
      return { ...area, toRow: last }
    })
    return affected.length === before ? rule : { ...rule, areas }
  })
  return { rules: extended, affected }
}
