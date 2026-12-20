import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['BINOM.DIST', 'BINOMDIST', 'BINOM.DIST.RANGE'],
  formulas: ['=ROUND(BINOM.DIST(2,4,A1,FALSE),8)', '=ROUND(BINOMDIST(2,4,A1,TRUE),8)', '=ROUND(BINOM.DIST.RANGE(4,A1,1,3),8)'],
  original: [0.375, 0.6875, 0.875],
  updated: [0.2109375, 0.94921875, 0.6796875],
  end: 'D1', prefixed: /(BINOM\.DIST(?:\.RANGE)?)\(/,
}

it('N05 reopens binomial masses and intervals from a separate XLSX copy [cap:FN-BINOM_DIST] [cap:FN-BINOMDIST] [cap:FN-BINOM_DIST_RANGE]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent binomial probability edits across clients [cap:FN-BINOM_DIST] [cap:FN-BINOMDIST] [cap:FN-BINOM_DIST_RANGE]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
