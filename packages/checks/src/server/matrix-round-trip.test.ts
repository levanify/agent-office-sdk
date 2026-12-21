import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const formulas = ['=MDETERM(MUNIT(A1*8)*2)', '=SUM(MUNIT(A1*8))'] as const
const original = [16, 4] as const
const updated = [4, 2] as const
const row = { names: ['MDETERM', 'MUNIT'], formulas, original, updated, end: 'C1', prefixed: /(MUNIT)\(/ }

it('N05 recalculates matrix results on XLSX reopen [cap:FN-MDETERM] [cap:FN-MUNIT]', () => {
  expect(checkNumericReopen(row)).toEqual(updated)
})

it('N05 T16 deduplicates concurrent matrix edits in an independent copy [cap:FN-MDETERM] [cap:FN-MUNIT]', async () => {
  expect(await checkNumericRetry(row)).toEqual([original])
}, 120_000)
