import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['POISSON', 'POISSON.DIST', 'GAMMADIST', 'GAMMA.DIST'],
  formulas: ['=ROUND(POISSON(2,A1,FALSE),8)', '=ROUND(POISSON.DIST(2,A1,TRUE),8)', '=ROUND(GAMMADIST(A1,2,1,FALSE),8)', '=ROUND(GAMMA.DIST(A1,2,1,TRUE),8)'],
  original: [0.07581633, 0.98561232, 0.30326533, 0.09020401],
  updated: [0.02433752, 0.9978385, 0.1947002, 0.02649902],
  end: 'E1', prefixed: /(POISSON\.DIST|GAMMA\.DIST)\(/,
}

it('N05 reopens gamma and Poisson distributions in a separate workbook [cap:FN-POISSON] [cap:FN-POISSON_DIST] [cap:FN-GAMMADIST] [cap:FN-GAMMA_DIST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent probability edits in an independent copy [cap:FN-POISSON] [cap:FN-POISSON_DIST] [cap:FN-GAMMADIST] [cap:FN-GAMMA_DIST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
