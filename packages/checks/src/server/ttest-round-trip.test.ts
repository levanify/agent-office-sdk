import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['T.TEST', 'TTEST'],
  formulas: ['=ROUND(T.TEST({1,2,3}*A1,{1,2,4},2,1),8)', '=ROUND(TTEST({1,2,3}*A1,{1,2,4},2,3),8)'],
  original: [0.15672596, 0.26634728],
  updated: [0.13172926, 0.170154],
  end: 'C1', prefixed: /(T\.TEST)\(/,
}

it('N05 reopens paired and unequal variance t tests from a separate XLSX copy [cap:FN-T_TEST] [cap:FN-TTEST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent two-sample t edits across clients [cap:FN-T_TEST] [cap:FN-TTEST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
