import { expect, it } from 'vitest'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 limits computed arrays without padding and updates clipped dependencies [cap:FN-ARRAY_CONSTRAIN]', () => {
  const book = worked({ A1: 3, A2: 1, A3: 2, B1: 'C', B2: 'A', B3: 'B',
    D1: { formula: 'ARRAY_CONSTRAIN(SORT(A1:B3),2,3)', kind: 'dynamic' }, G1: '=ROWS(D1#)', G2: '=COLUMNS(D1#)' })
  expect(book.values('D1', 'E1', 'D2', 'E2', 'G1', 'G2')).toEqual([1, 'A', 2, 'B', 2, 2])
  book.type({ A1: 0 })
  expect(book.values('D1', 'E1', 'D2', 'E2')).toEqual([0, 'C', 1, 'A'])
  expect(resultOfFormula('ARRAY_CONSTRAIN({1,2;3,4},0,1)')).toBe('#VALUE!')
  expect(resultOfFormula('ARRAY_CONSTRAIN({1,2;3,4},1,-1)')).toBe('#VALUE!')
  expect(resultOfFormula('ARRAY_CONSTRAIN({7,8},1,1)')).toBe(7)
})

it('N05 flattens ranges by row and preserves every blank and error position [cap:FN-FLATTEN]', () => {
  const file = worked({ A1: 1, B1: 2, A2: 3, B2: 4, B3: 5, B4: 6,
    D1: { formula: 'FLATTEN(A1:B2,"middle",B3:B4)', kind: 'dynamic' }, E1: '=ROWS(D1#)' })
  expect(file.values('D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'D7', 'E1')).toEqual([1, 2, 3, 4, 'middle', 5, 6, 7])
  file.type({ B1: undefined, A2: '=1/0' })
  expect(file.values('D1', 'D3', 'D4', 'D7', 'E1')).toEqual([1, '#DIV/0!', 4, 6, 7])
  expect(resultOfFormula('FLATTEN(A:A,1)', {}, 'B1')).toBe('#NUM!')
})

it('N05 recovers a blocked row-major spill after the obstruction is removed [cap:FN-FLATTEN] [cap:FN-ARRAY_CONSTRAIN]', () => {
  const file = worked({ A1: { formula: 'FLATTEN(ARRAY_CONSTRAIN({1,2,3;4,5,6},2,2))', kind: 'dynamic' }, A3: 'occupied' })
  expect(file.values('A1', 'A3')).toEqual(['#SPILL!', 'occupied'])
  file.type({ A3: undefined })
  expect(file.values('A1', 'A2', 'A3', 'A4')).toEqual([1, 2, 4, 5])
})
