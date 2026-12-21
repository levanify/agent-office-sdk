import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['EXPON.DIST', 'EXPONDIST', 'WEIBULL.DIST', 'WEIBULL'],
  formulas: ['=ROUND(EXPON.DIST(A1,2,TRUE),8)', '=ROUND(EXPONDIST(A1,2,FALSE),8)', '=ROUND(WEIBULL.DIST(A1,2,1,TRUE),8)', '=ROUND(WEIBULL(A1,2,1,FALSE),8)'],
  original: [0.63212056, 0.73575888, 0.22119922, 0.77880078],
  updated: [0.39346934, 1.21306132, 0.06058694, 0.46970653],
  end: 'E1', prefixed: /(EXPON\.DIST|WEIBULL\.DIST)\(/,
}

it('N05 preserves exponential and Weibull results through XLSX reopen [cap:FN-EXPON_DIST] [cap:FN-EXPONDIST] [cap:FN-WEIBULL_DIST] [cap:FN-WEIBULL]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent distribution edits in an independent copy [cap:FN-EXPON_DIST] [cap:FN-EXPONDIST] [cap:FN-WEIBULL_DIST] [cap:FN-WEIBULL]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
