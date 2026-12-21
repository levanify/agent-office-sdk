import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['GAMMA', 'GAMMALN', 'GAMMALN.PRECISE'],
  formulas: ['=ROUND(GAMMA(A1),8)', '=ROUND(GAMMALN(A1),8)', '=ROUND(GAMMALN.PRECISE(A1),8)'],
  original: [1.77245385, 0.57236494, 0.57236494],
  updated: [3.62560991, 1.28802252, 1.28802252],
  end: 'D1', prefixed: /(GAMMA|GAMMALN\.PRECISE)\(/,
}

it('N05 preserves gamma names and values through XLSX reopen [cap:FN-GAMMA] [cap:FN-GAMMALN] [cap:FN-GAMMALN_PRECISE]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent gamma edits in an independent copy [cap:FN-GAMMA] [cap:FN-GAMMALN] [cap:FN-GAMMALN_PRECISE]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
