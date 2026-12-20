import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N09 catches an overflowing numeric token before arithmetic [cap:WORK-F1]', () => {
  expect(resultOfFormula('IFERROR(1E999,17)')).toBe(17)
  expect(resultOfFormula('IFERROR(-1E999,18)')).toBe(18)
  expect(resultOfFormula('1/1E999')).toBe('#NUM!')
  expect(resultOfFormula('IF(FALSE,1E999,19)')).toBe(19)
  expect(resultOfFormula('1E308')).toBe(1e308)
})

it('N12 keeps overflowing array constants local to their elements [cap:WORK-F1]', () => {
  const book = worked({ A1: '=IFERROR({1E999,2,-1E999,+1E999},7)' })
  expect(book.values('A1', 'B1', 'C1', 'D1')).toEqual([7, 2, 7, 7])
})

it('N05 rejects an unbounded permutation length before iteration [cap:WORK-F1] [cap:FN-PERMUTATIONA]', () => {
  expect(resultOfFormula('PERMUTATIONA(2,1E999)')).toBe('#NUM!')
  expect(resultOfFormula('PERMUTATIONA(2,10)')).toBe(1024)
})
