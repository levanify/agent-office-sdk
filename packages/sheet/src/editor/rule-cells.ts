import { writeBox, type Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { SheetReader } from '../model/workbook.ts'
import { readingAt } from './cell-words.ts'
import type { RuleGround } from './rule-limits.ts'
import type { SheetView } from './sheet-view.ts'

export const boxesOf = (sheet: SheetReader, areas: readonly Area[]): readonly Box[] => areas.flatMap((area) => boxIn(sheet, area) ?? [])
export const cellsOfRule = (sheet: SheetReader, areas: readonly Area[]): string => boxesOf(sheet, areas).map((box) => writeBox(box)).join(', ')
export function groundOfRule(view: SheetView, areas: readonly Area[]): RuleGround {
  const { book, sheet } = view, [first] = boxesOf(sheet, areas), spot = first === undefined ? view.state.choice.active : { row: first.fromRow, column: first.fromColumn }
  return { book, sheet, spot, reading: { ...readingAt(book, sheet, spot), format: 'General' } }
}
export const rulesInOrder = (sheet: SheetReader): readonly FormatRule[] => sheet.parts.formatRules.toSorted((a, b) => a.priority - b.priority)
export function formatNumber(sheet: SheetReader, id: string): number | undefined { const at = rulesInOrder(sheet).findIndex((r) => r.id === id); return at < 0 ? undefined : at + 1 }
export function inputNumber(sheet: SheetReader, id: string): number | undefined { const at = sheet.parts.inputRules.findIndex((r) => r.id === id); return at < 0 ? undefined : at + 1 }
export const oneBlock = 'Write one block of cells, such as B2:B20. A rule with several blocks keeps them while you leave its cells alone'
