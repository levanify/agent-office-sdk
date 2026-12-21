import { expect, it } from 'vitest'
import { WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { madeFile, opened } from './made-file.ts'

it('N12 follows a growing and shrinking angle spill with the precision of the opened workbook [cap:SH-39] [cap:FN-COS]', () => {
  const book = new WorkedWorkbook(opened(madeFile({ sheets: [{ rows: '' }], workbook: { after: '<calcPr calcId="125725"/>' } })))
  book.type({ A1: 2, B1: '=SEQUENCE(A1,1,0,90)', C1: '=COS(RADIANS(B1#))', D1: '=ROWS(C1#)' })
  const residual = 6.1257422745431e-17
  expect(book.values('D1', 'C1', 'C2', 'C3')).toEqual([2, 1, residual, null])
  book.type({ A1: 3 })
  expect(book.values('D1', 'C1', 'C2', 'C3')).toEqual([3, 1, residual, -1])
  book.type({ A1: 2 })
  expect(book.values('D1', 'C1', 'C2', 'C3')).toEqual([2, 1, residual, null])
})
