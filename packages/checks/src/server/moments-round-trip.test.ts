import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['SKEW', 'SKEW.P', 'KURT'],
  formulas: ['=ROUND(SKEW(A1,0,0,1,2),8)', '=ROUND(SKEW.P(A1,0,0,1,2),8)', '=ROUND(KURT(A1,0,0,1,2),8)'],
  original: [1.08851177, 0.73019589, 0.53571429],
  updated: [1.24339044, 0.83409167, 0.54725654],
  end: 'D1', prefixed: /(SKEW\.P)\(/,
}

it('N05 reopens editable moments from an independent XLSX copy [cap:FN-SKEW] [cap:FN-SKEW_P] [cap:FN-KURT]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent sample changes from both clients [cap:FN-SKEW] [cap:FN-SKEW_P] [cap:FN-KURT]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
