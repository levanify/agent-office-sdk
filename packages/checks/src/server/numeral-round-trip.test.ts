import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['ROMAN', 'ARABIC'], formulas: ['=LEN(ROMAN(A1*16))', '=ARABIC(ROMAN(A1*16))'],
  original: [4, 8], updated: [2, 4], end: 'C1', prefixed: /(ARABIC)\(/,
}

it('N05 recalculates numerals on XLSX reopen [cap:FN-ROMAN] [cap:FN-ARABIC]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent numeral edits in an independent copy [cap:FN-ROMAN] [cap:FN-ARABIC]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
