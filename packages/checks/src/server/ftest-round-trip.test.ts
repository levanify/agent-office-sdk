import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['F.TEST', 'FTEST'],
  formulas: ['=ROUND(F.TEST({0,1,2}*A1,{0,1,2}),8)', '=ROUND(FTEST({0,1,2,3,4}*A1,{0,1,2}),8)'],
  original: [0.4, 0.61728395],
  updated: [0.11764706, 0.11337868],
  end: 'C1', prefixed: /(F\.TEST)\(/,
}

it('N05 reopens two-sided variance tests from a separate XLSX copy [cap:FN-F_TEST] [cap:FN-FTEST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent sample scaling edits across clients [cap:FN-F_TEST] [cap:FN-FTEST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
