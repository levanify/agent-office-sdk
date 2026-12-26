import { describe, expect, it } from 'vitest'
import type { OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, refusedFor, unlikeOrders, type Asked } from './trying-edits.ts'

const cells = { S: { A1: 1, B2: 2, E5: 5 } }
const starts: Readonly<Record<string, () => OpenSheet>> = {
  'with nothing merged': () => made(cells),
  'with merged cells': () =>
    doing(
      made(cells),
      { edit: 'mergeCells', range: 'S!B2:C4', how: 'merge' },
      { edit: 'mergeCells', range: 'S!E5:F6', how: 'across' },
    ),
}
const merging: readonly Asked[] = ['S!B2:C4', 'S!A1:C3', 'S!E5:F6', 'S!B3:B4'].flatMap((range) =>
  ['merge', 'across', 'split'].map((how) => ({ edit: 'mergeCells', range, how, contentMayGo: true })),
)
const others: readonly Asked[] = [
  ...merging,
  ...[1, 2, 3, 4, 5, 6, 7].flatMap((row) => [
    { edit: 'insertRows', before: `S!${row}`, count: 1 },
    { edit: 'deleteRows', rows: `S!${row}:${row}` },
  ]),
  ...['A', 'B', 'C', 'D', 'E', 'F'].flatMap((column) => [
    { edit: 'insertColumns', before: `S!${column}`, count: 1 },
    { edit: 'deleteColumns', columns: `S!${column}:${column}` },
  ]),
  ...['B2', 'C3', 'B4', 'E6', 'F6'].flatMap((at) => [
    { edit: 'setCells', at: `S!${at}`, values: [[7]] },
    { edit: 'setNote', cell: `S!${at}`, text: 'Why' },
    { edit: 'insertCells', range: `S!${at}`, shift: 'down' },
    { edit: 'deleteCells', range: `S!${at}`, shift: 'left' },
  ]),
]

it('E03 one cell comes from a range alone, without saying how [cap:CMD-SPREADSHEET-MERGE-CELLS]', () => {
  const alone = { edit: 'mergeCells', range: 'S!B3:C4' }
  expect(refusedFor(made(cells), alone)).toBe('it was changed')
  const merges = (edit: Asked): unknown => doing(made(cells), edit).reader.sheets[0]?.parts.merges
  expect(merges(alone)).toEqual(merges({ ...alone, how: 'merge' }))
})
describe('two people around merged cells', () => {
  for (const [says, start] of Object.entries(starts))
    it(`E03 both notice it, or both orders end in the same cells, ${says}`, () => {
      expect(unlikeOrders(start(), merging, others)).toEqual([])
    })
})
