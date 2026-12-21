import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['GAMMA.INV', 'GAMMAINV', 'CHISQ.INV', 'CHISQ.INV.RT', 'CHIINV'],
  formulas: ['=ROUND(GAMMA.INV(A1,2,1),8)', '=ROUND(GAMMAINV(A1,1,2),8)', '=ROUND(CHISQ.INV(A1,4),8)', '=ROUND(CHISQ.INV.RT(A1,2),8)', '=ROUND(CHIINV(A1,4),8)'],
  original: [1.67834699, 1.38629436, 3.35669398, 1.38629436, 3.35669398],
  updated: [0.96127876, 0.57536414, 1.92255753, 2.77258872, 5.38526906],
  end: 'F1', prefixed: /(GAMMA\.INV|CHISQ\.INV|CHISQ\.INV\.RT)\(/,
}

it('N05 reopens inverse distributions in an independent XLSX copy [cap:FN-GAMMA_INV] [cap:FN-GAMMAINV] [cap:FN-CHISQ_INV] [cap:FN-CHISQ_INV_RT] [cap:FN-CHIINV]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent quantile edits in a separate workbook [cap:FN-GAMMA_INV] [cap:FN-GAMMAINV] [cap:FN-CHISQ_INV] [cap:FN-CHISQ_INV_RT] [cap:FN-CHIINV]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
