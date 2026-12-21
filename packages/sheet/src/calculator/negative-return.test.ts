import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 avoids a negative growth factor for a positive XIRR guess [cap:SH-42] [cap:FN-XIRR]', () => {
  const book = worked({ A1: -16, A2: 1, B1: 40000, B2: 41460, C1: 1.5, D1: '=XIRR(A1:A2,B1:B2,C1)' })
  expect(book.value('D1')).toBeCloseTo(-0.5, 7)
  book.type({ C1: 1 })
  expect(book.value('D1')).toBeCloseTo(-0.5, 7)
  book.type({ A1: 16, A2: -1, C1: 3 })
  expect(book.value('D1')).toBeCloseTo(-0.5, 7)
  book.type({ B2: 40731, C1: 1.5 })
  expect(book.value('D1')).toBeCloseTo((1 / 16) ** (365 / 731) - 1, 7)
  book.type({ C1: -1 })
  expect(book.value('D1')).toBe('#NUM!')
})
