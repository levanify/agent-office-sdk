import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['DSUM', 'DCOUNT', 'DCOUNTA', 'DGET'],
  formulas: [
    '=DSUM({"Group","Value";1,5;1,"x";2,7},A1*4,{"Group";1})',
    '=DCOUNT({"Group","Value";1,5;1,"x";2,7},A1*4,{"Group";1})',
    '=DCOUNTA({"Group","Value";1,5;1,"x";2,7},,{"Group";1})*A1',
    '=DGET({"Group","Value";1,5;1,"x";2,7},A1*4,{"Group";2})',
  ],
  original: [5, 1, 1, 7],
  updated: [2, 2, 0.5, 2],
  end: 'E1',
}

it('N05 reopens database field selectors and skipped count arguments in XLSX [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-DCOUNTA] [cap:FN-DGET]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 deduplicates concurrent database field edits across clients [cap:FN-DSUM] [cap:FN-DCOUNT] [cap:FN-DCOUNTA] [cap:FN-DGET]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
