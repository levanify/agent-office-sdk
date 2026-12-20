import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['BETA.DIST', 'BETADIST'],
  formulas: ['=ROUND(BETA.DIST(A1,2,3,FALSE),8)', '=ROUND(BETADIST(A1,2,3),8)'],
  original: [1.5, 0.6875],
  updated: [1.6875, 0.26171875],
  end: 'C1', prefixed: /(BETA\.DIST)\(/,
}

it('N05 reopens beta densities and probabilities from a separate XLSX copy [cap:FN-BETA_DIST] [cap:FN-BETADIST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent beta distribution edits across clients [cap:FN-BETA_DIST] [cap:FN-BETADIST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
