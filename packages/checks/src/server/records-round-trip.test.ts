import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['DSUM', 'DCOUNT', 'DCOUNTA', 'DGET'],
  formulas: [
    '=DSUM(H1:I4,A1*4,J1:J2)',
    '=DCOUNT(H1:I4,A1*4,J1:J2)',
    '=DCOUNTA(H1:I4,,J1:J2)*A1',
    '=DGET(H1:I4,A1*4,K1:K2)',
  ],
  original: [5, 1, 1, 7],
  updated: [2, 2, 0.5, 2],
  end: 'E1',
  beside: {
    at: 'Sheet1!H1:K4',
    values: [
      ['Group', 'Value', 'Group', 'Group'],
      [1, 5, 1, 2],
      [1, 'x', 0, 0],
      [2, 7, 0, 0],
    ],
  },
}

it('N05 reopens database field selectors and skipped count arguments in XLSX [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-DCOUNTA] [cap:FN-DGET]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent database field edits across clients [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-DCOUNTA] [cap:FN-DGET]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
