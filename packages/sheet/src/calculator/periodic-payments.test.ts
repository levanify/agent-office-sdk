import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'
import { writeCell } from './written-workbook.ts'

it('N05 budgets periodic return searches and settles a changed guess [cap:SH-42] [cap:FN-IRR]', () => {
  const book = worked({ A1: 0.003 })
  writeCell(book.book, 'S', 'B1', '=IRR({-1,' + '0,'.repeat(249) + '2},A1)')
  writeCell(book.book, 'S', 'B2', '=IRR({-1,2},A1)')
  book.calculator.recalculate({
    touched: book.book.takeTouched(),
    now: '2026-12-19T10:30:00',
    fresh: 'no',
    atMost: 1000,
  })
  expect(book.calculator.unfinished).toBe(true)
  expect(book.states('B1', 'B2')).toEqual(['missing', 'calculated'])
  expect(book.value('B2')).toBe(1)
  book.type({ A1: 0.002 })
  expect(book.calculator.unfinished).toBe(false)
  expect(book.state('B1')).toBe('calculated')
  expect((1 + Number(book.value('B1'))) ** 250).toBeCloseTo(2, 7)
})
