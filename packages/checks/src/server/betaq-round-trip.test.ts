import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['BETA.INV', 'BETAINV'],
  formulas: ['=ROUND(BETA.INV(A1,2,3),8)', '=ROUND(BETAINV(A1,3,2,1,3),8)'],
  original: [0.38572757, 2.22854486],
  updated: [0.24302208, 1.91264343],
  end: 'C1', prefixed: /(BETA\.INV)\(/,
}

it('N05 reopens inverse beta curves from a separate XLSX copy [cap:FN-BETA_INV] [cap:FN-BETAINV]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent inverse beta edits across clients [cap:FN-BETA_INV] [cap:FN-BETAINV]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
