import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['BINOM.INV', 'CRITBINOM'],
  formulas: ['=ROUND(BINOM.INV(12,A1,0.5),8)', '=ROUND(CRITBINOM(12,A1,0.9),8)'],
  original: [6, 8],
  updated: [3, 5],
  end: 'C1', prefixed: /(BINOM\.INV)\(/,
}

it('N05 reopens binomial threshold counts from a separate XLSX copy [cap:FN-BINOM_INV] [cap:FN-CRITBINOM]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent binomial threshold edits across clients [cap:FN-BINOM_INV] [cap:FN-CRITBINOM]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
