import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 reads the clock independently of the serial day without losing seconds [cap:FN-TIMEVALUE]', () => {
  const book = worked({ A1: '2:24 AM', B1: '=TIMEVALUE(A1)', C1: '=SECOND(B1)' })
  expect(book.value('B1')).toBe(0.1)
  book.type({ A1: '22-Aug-2011 6:35 AM' })
  expect(book.value('B1')).toBeCloseTo(395 / 1440, 14)
  book.type({ A1: '2024-02-29 23:59:59.25' })
  expect(book.value('B1')).toBeCloseTo(86399.25 / 86400, 14)
  expect(book.value('C1')).toBe(59)
})

it('N05 identifies noon and midnight and refuses malformed clock text [cap:FN-TIMEVALUE]', () => {
  const value = (input: string) => resultOfFormula('TIMEVALUE("' + input + '")')
  expect(['12:00 AM', '12:00 pm', ' 6:45 PM ', '18:45', '00:00'].map(value)).toEqual([0, 0.5, 0.78125, 0.78125, 0])
  for (const invalid of ['', 'not a time', '00:60', '12:10:60', '15:00 PM', '0:01 AM', '2023-02-29 06:00']) expect(value(invalid)).toBe('#VALUE!')
  expect(resultOfFormula('TIMEVALUE(1/0)')).toBe('#DIV/0!')
})
