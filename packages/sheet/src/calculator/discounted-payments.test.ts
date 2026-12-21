import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 rejects XIRR guesses that leave discounted payments out of balance [cap:FN-XIRR]', () => {
  const book = worked({
    A1: -1,
    A2: 1e14,
    A3: 0,
    B1: 40000,
    B2: 45110,
    B3: 45110,
    C1: 12,
    D1: '=XIRR(A1:A3,B1:B3,C1)',
    D2: '=XNPV(D1,A1:A3,B1:B3)',
  })
  expect(book.value('D1')).toBeCloseTo(9, 6)
  expect(book.value('D2')).toBeCloseTo(0, 6)
  book.type({ A1: 1, A2: -6e13, A3: -4e13, C1: 10 })
  expect(book.value('D1')).toBeCloseTo(9, 6)
  book.type({ A1: -1, A2: '=2^50', A3: 0, B2: 58250, B3: 58250, C1: 1.5 })
  expect(book.value('D1')).toBeCloseTo(1, 6)
  book.type({ C1: 1 })
  expect(book.value('D1')).toBe(1)
})
