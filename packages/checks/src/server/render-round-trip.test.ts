import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['ARRAYTOTEXT', 'VALUETOTEXT'],
  formulas: ['=LEN(ARRAYTOTEXT(A1,1))', '=LEN(VALUETOTEXT(A1,1))'],
  original: [5, 3],
  updated: [6, 4],
  end: 'C1', prefixed: /(ARRAYTOTEXT|VALUETOTEXT)\(/,
}

it('N05 reopens strict text formulas with Excel prefixes in XLSX [cap:FN-ARRAYTOTEXT] [cap:FN-VALUETOTEXT]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 retries concurrent typed text edits across clients [cap:FN-ARRAYTOTEXT] [cap:FN-VALUETOTEXT]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
