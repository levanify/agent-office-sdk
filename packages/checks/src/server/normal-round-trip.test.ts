import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['GAUSS', 'PHI', 'STANDARDIZE', 'NORMDIST', 'NORMINV', 'NORMSINV', 'NORM.DIST', 'NORM.INV'],
  formulas: ['=ROUND(GAUSS(A1),8)', '=ROUND(PHI(A1),8)', '=STANDARDIZE(A1,1,2)', '=ROUND(NORMDIST(A1,0,1,TRUE),8)', '=ROUND(NORMINV(A1,2,3),8)', '=ROUND(NORMSINV(A1),8)', '=ROUND(NORM.DIST(A1,0,1,TRUE),8)', '=ROUND(NORM.INV(A1,2,3),8)'],
  original: [0.19146246, 0.35206533, -0.25, 0.69146246, 2, 0, 0.69146246, 2],
  updated: [0.09870633, 0.38666812, -0.375, 0.59870633, -0.02346925, -0.67448975, 0.59870633, -0.02346925],
  end: 'I1', prefixed: /(GAUSS|PHI|NORM\.DIST|NORM\.INV)\(/,
}

it('N05 recalculates normal probabilities on XLSX reopen [cap:FN-GAUSS] [cap:FN-PHI] [cap:FN-STANDARDIZE] [cap:FN-NORMDIST] [cap:FN-NORMINV] [cap:FN-NORMSINV] [cap:FN-NORM_DIST] [cap:FN-NORM_INV]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent normal edits in an independent copy [cap:FN-GAUSS] [cap:FN-PHI] [cap:FN-STANDARDIZE] [cap:FN-NORMDIST] [cap:FN-NORMINV] [cap:FN-NORMSINV] [cap:FN-NORM_DIST] [cap:FN-NORM_INV]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
