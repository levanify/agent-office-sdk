import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['AVEDEV', 'DEVSQ', 'VARA', 'VARPA', 'STDEVA', 'STDEVPA'],
  formulas: ['=ROUND(AVEDEV(A1,1,3),8)', '=ROUND(DEVSQ(A1,1,3),8)', '=ROUND(VARA(A1,1,3),8)', '=ROUND(VARPA(A1,1,3),8)', '=ROUND(STDEVA(A1,1,3),8)', '=ROUND(STDEVPA(A1,1,3),8)'],
  original: [1, 3.5, 1.75, 1.16666667, 1.32287566, 1.08012345],
  updated: [1.05555556, 4.04166667, 2.02083333, 1.34722222, 1.42156018, 1.16069902], end: 'G1',
}

it('N05 recalculates sample spread on XLSX reopen [cap:FN-AVEDEV] [cap:FN-DEVSQ] [cap:FN-VARA] [cap:FN-VARPA] [cap:FN-STDEVA] [cap:FN-STDEVPA]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent sample edits in an independent copy [cap:FN-AVEDEV] [cap:FN-DEVSQ] [cap:FN-VARA] [cap:FN-VARPA] [cap:FN-STDEVA] [cap:FN-STDEVPA]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
