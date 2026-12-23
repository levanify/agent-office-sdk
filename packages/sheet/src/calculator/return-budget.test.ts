import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'
import { writeCell } from './written-workbook.ts'

it('N05 bounds XIRR input expansion and discounted payment trials [cap:FN-XIRR]', () => {
  const book = worked({ A1: -1, A2: 2, B1: 40000, B2: 40365, C1: 0.2 })
  const cash = Array.from({ length: 64 }, () => 0.03125),
    dates = cash.map(() => 40365)
  writeCell(book.book, 'S', 'D1', '=XIRR({-1,' + cash.join(',') + '},{40000,' + dates.join(',') + '},C1)')
  writeCell(book.book, 'S', 'D2', '=XIRR(A1:A5000,B1:B5000,C1)')
  writeCell(book.book, 'S', 'D3', '=XIRR(A1:A2,B1:B2,C1)')
  book.calculator.recalculate({
    touched: book.book.takeTouched(),
    now: '2026-12-19T10:30:00',
    fresh: 'no',
    atMost: 1000,
  })
  expect(book.calculator.unfinished).toBe(true)
  expect(book.states('D1', 'D2', 'D3')).toEqual(['missing', 'missing', 'calculated'])
  expect(book.value('D3')).toBeCloseTo(1, 6)
  book.type({ C1: 0.3 })
  expect(book.calculator.unfinished).toBe(false)
  expect(book.value('D1')).toBeCloseTo(1, 6)
  expect(book.value('D2')).toBe('#NUM!')
  expect(book.value('D3')).toBeCloseTo(1, 6)
})
