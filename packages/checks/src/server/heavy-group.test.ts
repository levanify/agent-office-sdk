import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { idIn } from './test-office.ts'

const rows = 3_000,
  heavy = 2_500
const answer = (first: number, upTo: number): number =>
  Array.from({ length: rows }, (_, i) => (i === 0 ? first : i + 1))
    .filter((n) => n <= upTo)
    .reduce((sum, n) => sum + n, 0)
it('A01 S19 calculates and saves a heavy group of edits that use the results of each other, and takes it back', async () => {
  const files = await openFiles()
  try {
    const { acme, boss } = files,
      id = await sheetWith(
        boss,
        'Heavy',
        Array.from({ length: rows }, (_, i) => [
          i + 1,
          i < heavy ? `=SUMPRODUCT((A$1:A$${rows}<=A${i + 1})*A$1:A$${rows})` : null,
        ]),
        acme.shared,
      ),
      before = await cellsIn(boss, id, 'Sheet1!A1:F3')
    const made = await boss.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[2]] },
      { edit: 'setCells', at: 'Sheet1!D1', values: [['=INDEX(A1:A3,2)*B2']] },
      { edit: 'fillCells', range: 'Sheet1!D1:F1', direction: 'right' },
      { edit: 'copyCells', from: 'Sheet1!B2:B3', to: 'Sheet1!D2', what: 'values' },
      { edit: 'setCells', at: 'Sheet1!E2', values: [['=D3-D2']] },
    ])
    const after = await cellsIn(boss, id, 'Sheet1!A1:F3')
    expect(after[1]?.slice(0, 5)).toEqual([2, answer(2, 2), null, answer(2, 2), 3])
    expect(after[2]?.[3]).toBe(answer(2, 3))
    expect(after[0]?.[3]).toBe(2 * answer(2, 2))
    await boss.do('undo', { of: [idIn(made, 'change')], changeId: boss.changeId() })
    expect(await cellsIn(boss, id, 'Sheet1!A1:F3')).toEqual(before)
  } finally {
    await files.close()
  }
}, 240_000)
