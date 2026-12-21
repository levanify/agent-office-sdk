import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['PROB'],
  formulas: ['=PROB({0.25,0.5,1},{0.25,0.5,0.25},A1)', '=PROB({0.25,0.5,1},{0.25,0.5,0.25},A1,1)'],
  original: [0.5, 0.75],
  updated: [0.25, 1],
  end: 'C1',
}

it('N05 reopens point and interval probabilities from an independent XLSX copy [cap:FN-PROB]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent probability limit edits across clients [cap:FN-PROB]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
