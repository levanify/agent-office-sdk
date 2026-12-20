import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const formulas = ['=SUMX2MY2(A1*8,1)', '=SUMX2PY2(A1*8,1)', '=SUMXMY2(A1*8,1)'] as const
const original = [15, 17, 9] as const
const updated = [3, 5, 1] as const
const row = { names: ['SUMX2MY2', 'SUMX2PY2', 'SUMXMY2'], formulas, original, updated, end: 'D1' }

it('N05 recalculates paired results on XLSX reopen [cap:FN-SUMX2MY2] [cap:FN-SUMX2PY2] [cap:FN-SUMXMY2]', () => {
  expect(checkNumericReopen(row)).toEqual(updated)
})

it('N05 T16 deduplicates concurrent paired edits in an independent copy [cap:FN-SUMX2MY2] [cap:FN-SUMX2PY2] [cap:FN-SUMXMY2]', async () => {
  expect(await checkNumericRetry(row)).toEqual([original])
}, 120_000)
