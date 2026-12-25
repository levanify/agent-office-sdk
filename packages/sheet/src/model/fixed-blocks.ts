import type { Area } from './cell.ts'
import type { ColumnKey, RowKey } from './ids.ts'
import type { SheetReader } from './workbook.ts'

export interface FixedBlock {
  readonly kind: 'array' | 'data_table'
  readonly area: Area
}
export interface BlockFormula {
  readonly row: RowKey
  readonly column: ColumnKey
  readonly kind: 'array' | 'data_table' | 'dynamic'
  readonly area: Area | undefined
}
export function blockFormulasIn(sheet: Pick<SheetReader, 'filledRows'>): readonly BlockFormula[] {
  const found: BlockFormula[] = []
  for (const [row, line] of sheet.filledRows)
    for (const [column, { formula }] of line)
      if (formula !== undefined && formula.kind !== 'plain')
        found.push({ row, column, kind: formula.kind, area: formula.area })
  return found
}
export function fixedBlocksIn(sheet: Pick<SheetReader, 'filledRows'>): readonly FixedBlock[] {
  const found: FixedBlock[] = []
  for (const line of sheet.filledRows.values())
    for (const { formula } of line.values())
      if (formula?.area !== undefined && (formula.kind === 'array' || formula.kind === 'data_table'))
        found.push({ kind: formula.kind, area: formula.area })
  return found
}
