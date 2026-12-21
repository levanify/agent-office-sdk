import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 keeps single predictor trends across extreme changes of units [cap:FN-TREND]', () => {
  const book = worked({
    A1: 1e200,
    A2: 2e200,
    A3: 3e200,
    B1: 5,
    B2: 7,
    B3: 9,
    C1: 4e200,
    C2: 5e200,
    D1: '=TREND(B1:B3,A1:A3,C1:C2)',
  })
  expect(book.value('D1')).toBeCloseTo(11, 12)
  expect(book.value('D2')).toBeCloseTo(13, 12)
  book.type({ A1: 1e-200, A2: 2e-200, A3: 3e-200, C1: 4e-200, C2: 5e-200 })
  expect(book.value('D1')).toBeCloseTo(11, 12)
  expect(book.value('D2')).toBeCloseTo(13, 12)
  book.type({ B2: '=NA()' })
  expect(book.value('D1')).toBe('#N/A')
  expect(resultOfFormula('TREND({3,6,9},{1E200,2E200,3E200},4E200,FALSE)')).toBeCloseTo(12, 12)
  expect(resultOfFormula('TREND({6E307,7E307,8E307},{1,2,3},4)/1E307')).toBeCloseTo(9, 12)
  expect(resultOfFormula('TREND({1,4,9,16,25,36,49,64,81,100},,2)')).toBe(0)
})
