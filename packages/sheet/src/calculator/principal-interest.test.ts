import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 preserves whole interest payments near the end of a loan [cap:FN-ISPMT]', () => {
  const book = worked({
    A1: '=ISPMT(0.23,20,60,3000)', A2: '=ISPMT(0.05,44,60,5400)', A3: '=ISPMT(0.11,50,60,6000)',
    A4: '=ISPMT(0.15,54,60,6400)', A5: '=ISPMT(0.2,59,60,6900)', A6: '=ISPMT(0.2,60,60,6900)',
    A7: '=ISPMT(0.2,1,0,6900)', A8: '=ISPMT(1,1000000000000-1,1000000000000,1000000000000)',
  })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5')).toEqual([-460, -72, -110, -96, -23])
  expect(book.values('A6', 'A7', 'A8')).toEqual([0, '#DIV/0!', -1])
})
