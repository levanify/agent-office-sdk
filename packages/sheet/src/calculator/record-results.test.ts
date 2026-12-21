import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 counts populated DGET outputs after matching records [cap:FN-DGET]', () => {
  const book = worked({
    A1: 'Key',
    B1: 'Value',
    A2: 1,
    A3: 1,
    A4: 1,
    B3: '=""',
    B4: 'found',
    C1: 'Key',
    C2: 1,
    D1: '=DGET(A1:B4,"Value",C1:C2)',
  })
  expect(book.value('D1')).toBe('found')
  for (const value of [false, 0, ' ']) {
    book.type({ B4: value })
    expect(book.value('D1')).toBe(value)
  }
  book.type({ B2: 'other' })
  expect(book.value('D1')).toBe('#NUM!')
  book.type({ B2: undefined, B4: undefined })
  expect(book.value('D1')).toBe('#VALUE!')
  book.type({ B4: '=NA()' })
  expect(book.value('D1')).toBe('#N/A')
})
