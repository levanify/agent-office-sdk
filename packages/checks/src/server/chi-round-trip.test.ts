import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['CHISQ.DIST', 'CHISQ.DIST.RT', 'CHIDIST'],
  formulas: ['=ROUND(CHISQ.DIST(A1,2,TRUE),8)', '=ROUND(CHISQ.DIST.RT(A1,2),8)', '=ROUND(CHIDIST(A1,1),8)'],
  original: [0.22119922, 0.77880078, 0.47950012],
  updated: [0.1175031, 0.8824969, 0.61707508],
  end: 'D1', prefixed: /(CHISQ\.DIST|CHISQ\.DIST\.RT)\(/,
}

it('N05 preserves chi-square tails through XLSX reopen [cap:FN-CHISQ_DIST] [cap:FN-CHISQ_DIST_RT] [cap:FN-CHIDIST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent chi-square edits in an independent copy [cap:FN-CHISQ_DIST] [cap:FN-CHISQ_DIST_RT] [cap:FN-CHIDIST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
