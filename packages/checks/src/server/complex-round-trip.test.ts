import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['IMLOG', 'IMTANH', 'IMCOTH'],
  formulas: ['=IMREAL(IMLOG(A1,2))', '=ROUND(IMREAL(IMTANH(A1)),8)', '=ROUND(IMREAL(IMCOTH(A1)),8)'],
  original: [-1, 0.46211716, 2.16395341], updated: [-2, 0.24491866, 4.08298817], end: 'D1',
}

it('N05 recalculates complex extension results on XLSX reopen [cap:FN-IMLOG] [cap:FN-IMCOTH] [cap:FN-IMTANH]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent complex edits in an independent copy [cap:FN-IMLOG] [cap:FN-IMCOTH] [cap:FN-IMTANH]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
