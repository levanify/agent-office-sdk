import { expect, it } from 'vitest'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'

const row = {
  names: ['MARGINOFERROR', 'ISBETWEEN'],
  formulas: ['=ROUND(MARGINOFERROR({0,2},A1),8)', '=IF(ISBETWEEN(A1,0.25,0.5,FALSE,TRUE),1,0)'],
  original: [1, 1],
  updated: [0.41421356, 0],
  end: 'C1',
}

it('N05 reopens margin and interval formulas in a separate XLSX workbook [cap:FN-MARGINOFERROR] [cap:FN-ISBETWEEN]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 retries concurrent margin and interval edits across clients [cap:FN-MARGINOFERROR] [cap:FN-ISBETWEEN]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)
