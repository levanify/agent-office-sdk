import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['ROUNDBANK'], formulas: ['=ROUNDBANK(A1*5,0)', '=ROUNDBANK(-A1*7,0)'],
  original: [2, -4], updated: [1, -2], end: 'C1',
}

it('N05 recalculates half-even rounding on XLSX reopen [cap:FN-ROUNDBANK]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent rounding edits in an independent copy [cap:FN-ROUNDBANK]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
