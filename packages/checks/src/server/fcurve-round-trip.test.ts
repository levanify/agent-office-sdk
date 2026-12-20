import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['F.DIST', 'F.DIST.RT', 'FDIST'],
  formulas: ['=ROUND(F.DIST(A1,4,6,TRUE),8)', '=ROUND(F.DIST.RT(A1,4,6),8)', '=ROUND(FDIST(A1,6,4),8)'],
  original: [0.26171875, 0.73828125, 0.78633903],
  updated: [0.10037484, 0.89962516, 0.93545523],
  end: 'D1', prefixed: /(F\.DIST(?:\.RT)?)\(/,
}

it('N05 reopens F distribution tails from a separate XLSX copy [cap:FN-F_DIST] [cap:FN-F_DIST_RT] [cap:FN-FDIST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent variance ratio edits across clients [cap:FN-F_DIST] [cap:FN-F_DIST_RT] [cap:FN-FDIST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
