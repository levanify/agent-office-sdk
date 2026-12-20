import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['NEGBINOM.DIST', 'NEGBINOMDIST'],
  formulas: ['=ROUND(NEGBINOM.DIST(2,3,A1,TRUE),9)', '=ROUND(NEGBINOMDIST(2,3,A1),9)'],
  original: [0.5, 0.1875],
  updated: [0.103515625, 0.052734375],
  end: 'C1', prefixed: /(NEGBINOM\.DIST)\(/,
}

it('N05 reopens failure count distributions from a separate XLSX copy [cap:FN-NEGBINOM_DIST] [cap:FN-NEGBINOMDIST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent failure probability edits across clients [cap:FN-NEGBINOM_DIST] [cap:FN-NEGBINOMDIST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
