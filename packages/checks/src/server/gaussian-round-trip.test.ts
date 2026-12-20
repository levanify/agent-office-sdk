import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['ERF', 'ERFC', 'ERF.PRECISE', 'ERFC.PRECISE'],
  formulas: ['=ROUND(ERF(A1),8)', '=ROUND(ERFC(A1),8)', '=ROUND(ERF.PRECISE(A1),8)', '=ROUND(ERFC.PRECISE(A1),8)'],
  original: [0.52049988, 0.47950012, 0.52049988, 0.47950012], updated: [0.27632639, 0.72367361, 0.27632639, 0.72367361],
  end: 'E1', prefixed: /(ERFC?\.PRECISE)\(/,
}

it('N05 recalculates Gaussian results on XLSX reopen [cap:FN-ERF] [cap:FN-ERFC] [cap:FN-ERF_PRECISE] [cap:FN-ERFC_PRECISE]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent Gaussian edits in an independent copy [cap:FN-ERF] [cap:FN-ERFC] [cap:FN-ERF_PRECISE] [cap:FN-ERFC_PRECISE]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
