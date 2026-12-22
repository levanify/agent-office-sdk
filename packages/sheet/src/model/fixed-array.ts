import type { Box } from './address.ts'
import { boxIn } from './boxes.ts'
import type { Cell } from './cell.ts'
import type { SheetReader } from './workbook.ts'
export function fixedArrayBox(sheet: SheetReader, cell: Cell | undefined): Box | undefined {
  const owner = cell?.spilledFrom,
    formula = (owner === undefined ? cell : sheet.cell(owner.row, owner.column))?.formula
  return formula?.kind === 'array' && formula.area !== undefined ? boxIn(sheet, formula.area) : undefined
}
