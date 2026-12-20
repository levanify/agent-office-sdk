import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['HYPGEOM.DIST', 'HYPGEOMDIST'],
  formulas: ['=ROUND(HYPGEOM.DIST(A1*4,4,8,20,TRUE),8)', '=ROUND(HYPGEOMDIST(A1*4,4,8,20),8)'],
  original: [0.84685243, 0.38142415],
  updated: [0.46542828, 0.36326109],
  end: 'C1', prefixed: /(HYPGEOM\.DIST)\(/,
}

it('N05 reopens finite population probabilities from a separate XLSX copy [cap:FN-HYPGEOM_DIST] [cap:FN-HYPGEOMDIST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent finite population edits across clients [cap:FN-HYPGEOM_DIST] [cap:FN-HYPGEOMDIST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
