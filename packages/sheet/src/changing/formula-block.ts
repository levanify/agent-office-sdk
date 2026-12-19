import { areaIn } from '../model/boxes.ts'
import type { Formula } from '../model/cell.ts'
import { spotsIn, type Here } from './edit-parts.ts'
import { putWrites } from './put-writes.ts'
import type { Recording } from './recording.ts'

export function putFormulaBlock(to: Recording, { sheet, box }: Here, formula: Formula): void {
  const first = areaIn(sheet, box)
  if (first === undefined) throw new Error('The formula needs a checked range')
  const spots = spotsIn(sheet, box), from = { row: first.fromRow, column: first.fromColumn }
  putWrites(to, sheet.id, spots.map((s) => ({ ...s, content: {} })))
  for (const { row, column } of spots) to.content(sheet.id, row, column, row === from.row && column === from.column ? { typed: null, formula: { ...formula, area: first }, result: { state: 'missing' } } : { typed: null, result: { state: 'missing' }, spilledFrom: from })
}
