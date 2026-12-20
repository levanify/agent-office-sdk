import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['T.INV', 'T.INV.2T', 'TINV', 'CONFIDENCE.T'],
  formulas: ['=ROUND(T.INV(A1,4),8)', '=ROUND(T.INV.2T(A1,4),8)', '=ROUND(TINV(A1,6),8)', '=ROUND(CONFIDENCE.T(A1,2,5),8)'],
  original: [0, 0.74069708, 0.7175582, 0.66249961],
  updated: [-0.74069708, 1.34439756, 1.27334931, 1.20246573],
  end: 'E1', prefixed: /(T\.INV(?:\.2T)?|CONFIDENCE\.T)\(/,
}

it('N05 reopens Student t quantiles and confidence widths from a separate XLSX copy [cap:FN-T_INV] [cap:FN-T_INV_2T] [cap:FN-TINV] [cap:FN-CONFIDENCE_T]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent Student rank edits across clients [cap:FN-T_INV] [cap:FN-T_INV_2T] [cap:FN-TINV] [cap:FN-CONFIDENCE_T]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
