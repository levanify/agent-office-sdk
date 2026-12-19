import type { Area } from './cell.ts'
import type { SheetReader } from './workbook.ts'

export interface FixedBlock { readonly kind: 'array' | 'data_table'; readonly area: Area }
export function fixedBlocksIn(sheet: Pick<SheetReader, 'filledRows'>): readonly FixedBlock[] {
  const found: FixedBlock[] = []
  for (const line of sheet.filledRows.values()) for (const { formula } of line.values()) if (formula?.area !== undefined && (formula.kind === 'array' || formula.kind === 'data_table')) found.push({ kind: formula.kind, area: formula.area })
  return found
}
