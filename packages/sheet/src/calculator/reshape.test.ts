import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

it('N05 picks columns and rows in request order, including negative, repeated and vector indices', () => {
  const book = worked({ A1: '=CHOOSECOLS(SEQUENCE(2,3),-1,1,-1)', A5: '=CHOOSEROWS(A1#,{2;1})', E1: '=SUM(A5#)' })
  expect(book.values('A1', 'B1', 'C1', 'A2', 'B2', 'C2')).toEqual([3, 1, 3, 6, 4, 6])
  expect(book.values('A5', 'B5', 'C5', 'A6', 'B6', 'C6', 'E1')).toEqual([6, 4, 6, 3, 1, 3, 23])
})
it('N05 wraps vectors in either direction and pads only the missing cells', () => {
  const book = worked({ A1: '=WRAPCOLS(SEQUENCE(5),2)', A5: '=WRAPROWS(SEQUENCE(1,5),3,"end")', A8: '=WRAPROWS({1;2},8)', A10: '=WRAPCOLS({3,4},8)' })
  expect(book.values('A1', 'B1', 'C1', 'A2', 'B2', 'C2')).toEqual([1, 3, 5, 2, 4, '#N/A'])
  expect(book.values('A5', 'B5', 'C5', 'A6', 'B6', 'C6')).toEqual([1, 2, 3, 4, 5, 'end'])
  expect(book.values('B8', 'C8', 'A11', 'A12')).toEqual([2, null, 4, null])
})
it('N05 expands without dropping embedded errors and recalculates past an obstruction', () => {
  const book = worked({ A1: '=EXPAND({1,2;3,#N/A},3,3,0)', C3: 'busy', E1: '=EXPAND(8,,2)', E4: '=EXPAND(6,2)' })
  expect(book.values('A1', 'E1', 'F1', 'E5')).toEqual(['#SPILL!', 8, '#N/A', '#N/A'])
  book.type({ C3: undefined })
  expect(book.values('A1', 'B1', 'A2', 'B2', 'C3', 'C2')).toEqual([1, 2, 3, '#N/A', 0, 0])
})
it('N05 refuses bad indices, matrix wrapping, shrinking, nonpositive widths and excessive dimensions', () => {
  const book = worked({ A1: '=CHOOSECOLS({1,2},0)', A2: '=CHOOSEROWS({1;2},-3)', A3: '=WRAPROWS(SEQUENCE(2,2),3)', A4: '=WRAPCOLS(1,0)', A5: '=EXPAND({1,2},1,1)', A6: '=EXPAND(1,1,16385)' })
  expect(book.values('A1', 'A2', 'A3', 'A4', 'A5', 'A6')).toEqual(['#VALUE!', '#VALUE!', '#VALUE!', '#NUM!', '#VALUE!', '#NUM!'])
})
it('N05 counts disjoint areas and reads the top-left formula, including a same-value formula update', () => {
  const book = worked({ A1: '=2+3', A2: 4, A3: '=1/0', C1: '=AREAS((A1:B2,A3,B3))', C2: '=AREAS(A1:A3)', C3: '=FORMULATEXT(A1:A2)', C4: '=FORMULATEXT(A2)', C5: '=FORMULATEXT(A3)' })
  expect(book.values('C1', 'C2', 'C3', 'C4', 'C5')).toEqual([3, 1, '=2+3', '#N/A', '=1/0'])
  book.type({ A1: '=1+4' })
  expect(book.value('C3')).toBe('=1+4')
})
