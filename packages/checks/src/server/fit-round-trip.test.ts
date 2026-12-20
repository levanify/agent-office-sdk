import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['CHISQ.TEST', 'CHITEST'],
  formulas: ['=ROUND(CHISQ.TEST({1,2,3}*A1,{1,1,1}),8)', '=ROUND(CHITEST({1,2;3,4}*A1,{1,1;1,1}),8)'],
  original: [0.77880078, 0.22067136],
  updated: [0.64564853, 0.34957481],
  end: 'C1', prefixed: /(CHISQ\.TEST)\(/,
}

it('N05 reopens observed and expected counts from a separate XLSX copy [cap:FN-CHISQ_TEST] [cap:FN-CHITEST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent table edits across clients [cap:FN-CHISQ_TEST] [cap:FN-CHITEST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
