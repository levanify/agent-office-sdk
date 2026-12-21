import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['Z.TEST', 'ZTEST'],
  formulas: ['=ROUND(Z.TEST({0,1,2,3},A1),8)', '=ROUND(ZTEST({0,1,2,3},A1,2),8)'],
  original: [0.06066763, 0.15865525],
  updated: [0.02640376, 0.10564977],
  end: 'C1', prefixed: /(Z\.TEST)\(/,
}

it('N05 reopens supplied and estimated deviations from a separate XLSX copy [cap:FN-Z_TEST] [cap:FN-ZTEST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent hypothesis edits across clients [cap:FN-Z_TEST] [cap:FN-ZTEST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
