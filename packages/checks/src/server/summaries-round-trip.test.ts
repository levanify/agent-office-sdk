import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const names = ['DAVERAGE', 'DMAX', 'DMIN', 'DPRODUCT', 'DSTDEV', 'DSTDEVP', 'DVAR', 'DVARP'] as const
const row = {
  names,
  formulas: names.map((name) => '=ROUND(' + name + '(K1:M4,A1*4+1,N1:N2),8)'),
  original: [6, 10, 2, 120, 4, 3.26598632, 16, 10.66666667],
  updated: [3, 5, 1, 15, 2, 1.63299316, 4, 2.66666667],
  end: 'I1',
  beside: {
    at: 'Sheet1!K1:N4',
    values: [
      ['K', 'X', 'Y', 'K'],
      [1, 1, 2, 1],
      [1, 3, 6, 0],
      [1, 5, 10, 0],
    ],
  },
}

it('N05 reopens database statistics and dynamic field selectors in XLSX [cap:FN-DAVERAGE] [cap:FN-DMAX] [cap:FN-DMIN] [cap:FN-DPRODUCT] [cap:FN-DSTDEV] [cap:FN-DSTDEVP] [cap:FN-DVAR] [cap:FN-DVARP]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 retries database statistic field edits across clients [cap:FN-DAVERAGE] [cap:FN-DMAX] [cap:FN-DMIN] [cap:FN-DPRODUCT] [cap:FN-DSTDEV] [cap:FN-DSTDEVP] [cap:FN-DVAR] [cap:FN-DVARP]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
