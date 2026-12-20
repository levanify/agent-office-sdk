import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['DELTA', 'GESTEP'], formulas: ['=DELTA(A1,0.5)', '=GESTEP(A1,0.375)'],
  original: [1, 1], updated: [0, 0], end: 'C1',
}

it('N05 recalculates numeric indicators on XLSX reopen [cap:FN-DELTA] [cap:FN-GESTEP]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent indicator edits in an independent copy [cap:FN-DELTA] [cap:FN-GESTEP]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
