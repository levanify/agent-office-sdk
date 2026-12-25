import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'
import { writeCell } from './written-workbook.ts'

it('N05 never shows a number that was worked out from a list for which the time ran out', () => {
  const book = worked({
    A1: 3,
    B1: '=SEQUENCE(A1)',
    D1: '=SUM(B1#)',
    D2: '=SUM(B1:B5)',
    D3: '=B2*10',
    D4: '=INDEX(B1#,2)',
    D5: '=SUM(D1:D4)',
  })
  const all = ['D1', 'D2', 'D3', 'D4', 'D5']
  expect(book.values(...all)).toEqual([6, 6, 20, 2, 34])
  writeCell(book.book, 'S', 'A1', 5000)
  book.calculator.recalculate({
    touched: book.book.takeTouched(),
    now: '2026-12-19T10:30:00',
    fresh: 'no',
    atMost: 1000,
  })
  expect(book.calculator.unfinished).toBe(true)
  expect(book.states('B1', 'B2', ...all)).toEqual(Array.from({ length: 7 }, () => 'missing'))
  book.type({ A1: 4 })
  expect(book.values(...all)).toEqual([10, 10, 20, 2, 42])
})
