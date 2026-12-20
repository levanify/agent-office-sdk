import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const formulas = ['=GCD(A1*12,4)', '=LCM(A1*12,5)', '=MULTINOMIAL(A1*12,2)'] as const
const original = [2, 30, 28] as const
const updated = [1, 15, 10] as const
const row = { names: ['GCD', 'LCM', 'MULTINOMIAL'], formulas, original, updated, end: 'D1' }

it('N05 recalculates integer results on XLSX reopen [cap:FN-GCD] [cap:FN-LCM] [cap:FN-MULTINOMIAL]', () => {
  expect(checkNumericReopen(row)).toEqual(updated)
})

it('N05 T16 deduplicates concurrent integer edits in an independent copy [cap:FN-GCD] [cap:FN-LCM] [cap:FN-MULTINOMIAL]', async () => {
  expect(await checkNumericRetry(row)).toEqual([original])
}, 120_000)
