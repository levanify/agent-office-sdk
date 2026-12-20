import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['T.DIST', 'T.DIST.RT', 'T.DIST.2T', 'TDIST'],
  formulas: ['=ROUND(T.DIST(A1,4,TRUE),8)', '=ROUND(T.DIST.RT(A1,4),8)', '=ROUND(T.DIST.2T(A1,4),8)', '=ROUND(TDIST(A1,6,1),8)'],
  original: [0.67833502, 0.32166498, 0.64332996, 0.31744],
  updated: [0.59254899, 0.40745101, 0.81490201, 0.40546349],
  end: 'E1', prefixed: /(T\.DIST(?:\.(?:RT|2T))?)\(/,
}

it('N05 reopens Student t tails from a separate XLSX copy [cap:FN-T_DIST] [cap:FN-T_DIST_RT] [cap:FN-T_DIST_2T] [cap:FN-TDIST]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent Student t edits across clients [cap:FN-T_DIST] [cap:FN-T_DIST_RT] [cap:FN-T_DIST_2T] [cap:FN-TDIST]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
