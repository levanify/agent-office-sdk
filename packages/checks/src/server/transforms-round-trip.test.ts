import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['FISHER', 'FISHERINV', 'LOGNORM.DIST', 'LOGNORMDIST', 'LOGNORM.INV', 'LOGINV', 'CONFIDENCE.NORM', 'CONFIDENCE'],
  formulas: ['=ROUND(FISHER(A1),8)', '=ROUND(FISHERINV(A1),8)', '=ROUND(LOGNORM.DIST(A1,0,1,TRUE),8)', '=ROUND(LOGNORMDIST(A1,0,1),8)', '=ROUND(LOGNORM.INV(A1,0,1),8)', '=ROUND(LOGINV(A1,0,1),8)', '=ROUND(CONFIDENCE.NORM(A1,2,4),8)', '=ROUND(CONFIDENCE(A1,2,4),8)'],
  original: [0.54930614, 0.46211716, 0.2441086, 0.2441086, 1.0, 1.0, 0.67448975, 0.67448975],
  updated: [0.25541281, 0.24491866, 0.08282852, 0.08282852, 0.50941628, 0.50941628, 1.15034938, 1.15034938],
  end: 'I1', prefixed: /(LOGNORM\.DIST|LOGNORM\.INV|CONFIDENCE\.NORM)\(/,
}

it('N05 preserves statistical transforms through XLSX reopen [cap:FN-FISHER] [cap:FN-FISHERINV] [cap:FN-LOGNORM_DIST] [cap:FN-LOGNORMDIST] [cap:FN-LOGNORM_INV] [cap:FN-LOGINV] [cap:FN-CONFIDENCE_NORM] [cap:FN-CONFIDENCE]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent statistical edits in an independent copy [cap:FN-FISHER] [cap:FN-FISHERINV] [cap:FN-LOGNORM_DIST] [cap:FN-LOGNORMDIST] [cap:FN-LOGNORM_INV] [cap:FN-LOGINV] [cap:FN-CONFIDENCE_NORM] [cap:FN-CONFIDENCE]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
