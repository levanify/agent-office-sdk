import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['AVERAGE.WEIGHTED'],
  formulas: ['=AVERAGE.WEIGHTED(2,A1,6,1-A1)', '=AVERAGE.WEIGHTED({2,4},{1,3},A1,4)'],
  original: [4, 2],
  updated: [5, 1.875],
  end: 'C1',
}

it('N05 reopens weighted averages using the extension spelling in XLSX [cap:FN-AVERAGE_WEIGHTED]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 retries the same weight change over two clients [cap:FN-AVERAGE_WEIGHTED]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
