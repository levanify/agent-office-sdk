import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['MODE.SNGL', 'MODE.MULT', 'FREQUENCY', 'TRIMMEAN'],
  formulas: ['=A1', '=0.375', '=MODE.SNGL(A1:C1)', '=SUM(MODE.MULT(A1:C1))', '=INDEX(FREQUENCY(A1:C1,{0.3,0.4}),1)', '=TRIMMEAN(A1:C1,0.75)'],
  original: [0.5, 0.375, 0.5, 0.5, 0, 0.5],
  updated: [0.25, 0.375, 0.25, 0.25, 2, 0.25],
  end: 'G1', prefixed: /(MODE\.SNGL|MODE\.MULT)\(/,
}

it('N05 preserves modes and frequency counts through XLSX reopen [cap:FN-MODE_SNGL] [cap:FN-MODE_MULT] [cap:FN-FREQUENCY] [cap:FN-TRIMMEAN]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent mode edits in an independent copy [cap:FN-MODE_SNGL] [cap:FN-MODE_MULT] [cap:FN-FREQUENCY] [cap:FN-TRIMMEAN]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
