import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 extrapolates TREND beyond the representable ratio of coordinates [cap:FN-TREND]', () => {
  const book = worked({
    A1: 1e200,
    A2: 2e200,
    A3: 3e200,
    B1: '=2*A1',
    B2: '=2*A2',
    B3: '=2*A3',
    C1: 1e-200,
    C2: '=TREND(B1:B3,A1:A3,C1,FALSE)/C1',
    D1: '=TREND({7,7,7},TRANSPOSE(A1:A3),C1)',
  })
  expect(book.value('C2')).toBeCloseTo(2, 12)
  book.type({ A1: 1e-200, A2: 2e-200, A3: 3e-200, C1: 1e200 })
  expect(book.value('C2')).toBeCloseTo(2, 12)
  expect(book.value('D1')).toBe(7)
  book.type({ C1: 1e308 })
  expect(book.value('C2')).toBe('#NUM!')
})
