import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['F.INV', 'F.INV.RT', 'FINV'],
  formulas: ['=ROUND(F.INV(A1,4,6),8)', '=ROUND(F.INV.RT(A1,4,6),8)', '=ROUND(FINV(A1,6,4),8)'],
  original: [0.94191327, 0.94191327, 1.06166888],
  updated: [0.48156375, 1.78715455, 2.07656825],
  end: 'D1', prefixed: /(F\.INV(?:\.RT)?)\(/,
}

it('N05 reopens inverse F tails from a separate XLSX copy [cap:FN-F_INV] [cap:FN-F_INV_RT] [cap:FN-FINV]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent F rank edits across clients [cap:FN-F_INV] [cap:FN-F_INV_RT] [cap:FN-FINV]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
