import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const formulas = ['=ROUND(SIN(A1),8)', '=ROUND(COS(A1),8)', '=ROUND(TAN(A1),8)', '=ROUND(COT(A1),8)', '=ROUND(CSC(A1),8)', '=ROUND(SEC(A1),8)'] as const
const original = [0.47942554, 0.87758256, 0.54630249, 1.83048772, 2.08582964, 1.13949393] as const
const updated = [0.24740396, 0.96891242, 0.25534192, 3.91631736, 4.0419725, 1.03208502] as const

const row = { names: ['SIN', 'COS', 'TAN', 'COT', 'CSC', 'SEC'], formulas, original, updated, end: 'G1', prefixed: /(COT|CSC|SEC)\(/ }

it('N05 recalculates circular results on XLSX reopen [cap:FN-SIN] [cap:FN-COS] [cap:FN-TAN] [cap:FN-COT] [cap:FN-CSC] [cap:FN-SEC]', () => {
  expect(checkNumericReopen(row)).toEqual(updated)
})

it('N05 T16 deduplicates concurrent circular edits in an independent copy [cap:FN-SIN] [cap:FN-COS] [cap:FN-TAN] [cap:FN-COT] [cap:FN-CSC] [cap:FN-SEC]', async () => {
  expect(await checkNumericRetry(row)).toEqual([original])
}, 120_000)
