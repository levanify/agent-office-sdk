import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['PERCENTILE.EXC', 'QUARTILE.EXC', 'PERCENTRANK.INC', 'PERCENTRANK.EXC', 'RANK.AVG'],
  formulas: ['=PERCENTILE.EXC({0,0.375,0.45,0.5,0.75,1,2},A1)', '=QUARTILE.EXC({1,2,4,8,16,32,64},A1*4)', '=PERCENTRANK.INC({0,0.25,0.5,1},A1)', '=PERCENTRANK.EXC({0,0.25,0.5,1},A1)', '=RANK.AVG(A1,A1:B1)'],
  original: [0.5, 8, 0.666, 0.6, 1.5],
  updated: [0.375, 2, 0.333, 0.4, 2],
  end: 'F1', prefixed: /(PERCENTILE\.EXC|QUARTILE\.EXC|PERCENTRANK\.INC|PERCENTRANK\.EXC|RANK\.AVG)\(/,
}

it('N05 preserves ranks and quartiles through XLSX reopen [cap:FN-PERCENTILE_EXC] [cap:FN-QUARTILE_EXC] [cap:FN-PERCENTRANK_INC] [cap:FN-PERCENTRANK_EXC] [cap:FN-RANK_AVG]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent rank edits in an independent copy [cap:FN-PERCENTILE_EXC] [cap:FN-QUARTILE_EXC] [cap:FN-PERCENTRANK_INC] [cap:FN-PERCENTRANK_EXC] [cap:FN-RANK_AVG]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
