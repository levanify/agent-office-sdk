import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N12 follows growing and shrinking spills without rounding a symmetric sample away from zero [cap:FN-SKEW] [cap:FN-SKEW_P] [cap:FN-KURT]', () => {
  const book = worked({ A1: 10, B1: '=SEQUENCE(A1)', C1: '=SKEW(B1#)', D1: '=SKEW.P(B1#)', E1: '=KURT(B1#)' })
  expect(book.values('C1', 'D1', 'E1')).toEqual([0, 0, expect.closeTo(-1.2, 12)])
  book.type({ A1: 10000 })
  expect(book.values('C1', 'D1', 'E1')).toEqual([0, 0, expect.closeTo(-1.2, 12)])
  book.type({ A1: 3 })
  expect(book.values('C1', 'D1', 'E1')).toEqual([0, 0, '#DIV/0!'])
  book.type({ A1: 2 })
  expect(book.values('C1', 'D1', 'E1')).toEqual(Array(3).fill('#DIV/0!'))
})
