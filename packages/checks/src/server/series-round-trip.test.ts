import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const formulas = ['=SERIESSUM(A1,0,1,{1,2,3})'] as const
const original = [2.75] as const
const updated = [1.6875] as const
const row = { names: ['SERIESSUM'], formulas, original, updated, end: 'B1' }

it('N05 recalculates series results on XLSX reopen [cap:FN-SERIESSUM]', () => {
  expect(checkNumericReopen(row)).toEqual(updated)
})

it('N05 T16 deduplicates concurrent series edits in an independent copy [cap:FN-SERIESSUM]', async () => {
  expect(await checkNumericRetry(row)).toEqual([original])
}, 120_000)
