import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('T02 leaves out a formula that would fill more new cells than there is memory for', () => {
  const book = worked({ D1: '=SEQUENCE(3,2)', G1: '=SUM(D1:E3)' })
  book.type({ A1: '=SEQUENCE(600000,1)' })
  expect(book.calculator.unfinished).toBe(true)
  expect(book.states('A1')).toEqual(['missing'])
  expect(book.values('A2', 'E3', 'G1')).toEqual([null, 6, 21])
  book.type({ A1: '=SEQUENCE(2000,1)' })
  expect(book.calculator.unfinished).toBe(false)
  expect(book.value('A2000')).toBe(2000)
})
it('T02 counts the new cells of all formulas together, and not the ones that were there', () => {
  const book = worked({ A1: '=SEQUENCE(300000,1)' })
  expect(book.value('A300000')).toBe(300000)
  book.type({ C1: 1, B1: '=SEQUENCE(300000,1)+C1' })
  expect(book.value('B300000')).toBe(300001)
  book.type({ D1: '=SEQUENCE(300000,1)', E1: '=SEQUENCE(300000,1)' })
  expect(book.calculator.unfinished).toBe(true)
  book.type({ C1: 2 })
  expect(book.value('B300000')).toBe(300002)
})
it('T02 counts the letters of long texts as work', () => {
  const long = worked({ A1: '=ROWS(REPT("a",32000)&SEQUENCE(20000))' }),
    made = worked({ A1: '=ROWS(MAP(SEQUENCE(20000),LAMBDA(x,REPT("b",32000))))' }),
    usual = worked({ A1: '=LEN(REPT("a",32000)&"b")', A2: '=ROWS("row "&SEQUENCE(20000))' })
  expect([long.state('A1'), made.state('A1')]).toEqual(['missing', 'missing'])
  expect(usual.values('A1', 'A2')).toEqual([32001, 20000])
})
