import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 compares numbers by their first 15 digits, and adds and subtracts all of them', () => {
  const book = worked({
    A1: 99.99999999999994,
    A2: 99.99999999999996,
    A3: 100.00000000000041,
    A4: 100.0000000000006,
    ...Object.fromEntries(
      [1, 2, 3, 4].flatMap((row) => [
        ['B' + row, `=A${row}=100`],
        ['C' + row, `=A${row}<100`],
        ['D' + row, `=A${row}>=100`],
        ['E' + row, `=A${row}<>100`],
      ]),
    ),
    F1: '=SUMPRODUCT(--(A1:A4=100))',
    F2: '=SUMPRODUCT(--(A1:A4>100))',
    F3: '=1234567890123455=1234567890123460',
    F4: '=A1-100=0',
  })
  expect([1, 2, 3, 4].map((row) => book.values('B' + row, 'C' + row, 'D' + row, 'E' + row))).toEqual([
    [false, true, false, true],
    [true, false, true, false],
    [true, false, true, false],
    [false, false, true, true],
  ])
  expect(book.values('F1', 'F2', 'F3', 'F4')).toEqual([2, 1, true, false])
})
it('N05 reads a date written as year, name of the month and day [cap:FN-DATEVALUE]', () => {
  const book = worked({
    A1: '=DATEVALUE("2020-FEB-01")',
    A2: '=DATEVALUE("2020 February 1")',
    A3: '=DATEVALUE("2020-FEB-30")',
  })
  expect(book.values('A1', 'A2')).toEqual([43_862, 43_862])
  expect(book.value('A3')).toBe('#VALUE!')
})
