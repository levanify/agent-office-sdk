import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['PEARSON', 'COVAR', 'STEYX'],
  formulas: ['=A1*2', '=A1+2', '=ROUND(PEARSON({1,2,3},A1:C1),8)', '=ROUND(COVAR({1,2,3},A1:C1),8)', '=ROUND(STEYX(A1:C1,{1,2,3}),8)'],
  original: [1, 2.5, 0.96076892, 0.66666667, 0.40824829],
  updated: [0.5, 2.25, 0.91766294, 0.66666667, 0.61237244],
  end: 'F1',
}

it('N05 recalculates paired statistics on XLSX reopen [cap:FN-PEARSON] [cap:FN-COVAR] [cap:FN-STEYX]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent paired edits in an independent copy [cap:FN-PEARSON] [cap:FN-COVAR] [cap:FN-STEYX]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
