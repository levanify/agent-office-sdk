import { expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

const list = (formula: string): { readonly formula: string; readonly kind: 'dynamic' } => ({
  formula,
  kind: 'dynamic',
})
it('S14 counts a list as Excel does when the division falls just short of a whole number', () => {
  const made = worked({ A1: 0.03, A2: 0.01, A3: 0.0025, B1: list('=SEQUENCE((A1-A2)/A3+1,,A2,A3)'), C1: '=ROWS(B1#)' })
  expect(made.values('B9', 'C1')).toEqual([0.03, 9])
  made.type({ A1: 0.0299 })
  expect(made.value('C1')).toBe(8)
})
it('S14 takes a part of a range inside a total', () => {
  const made = worked({ A1: 1, B1: 2, C1: 4, D1: 2, A3: '=SUM(TAKE(A1:C1,,-D1))', A4: '=AVERAGE(DROP(A1:C1,,D1))' })
  expect(made.values('A3', 'A4')).toEqual([6, 4])
  made.type({ D1: 1 })
  expect(made.values('A3', 'A4')).toEqual([4, 3])
})
it('S14 reads every number of a list with N', () => {
  const made = worked({
    A1: 5,
    A2: 'x',
    A3: true,
    B1: list('=N(VSTACK(A1:A3,2)*1=5)'),
    C1: list('=SUM(N(VSTACK(A1,A3)))'),
  })
  expect(made.values('B1', 'B4', 'C1')).toEqual([1, 0, 6])
})
it('S14 gives the same when a repeated step changes nothing more, and when each step differs', () => {
  const made = worked({
    A1: 10,
    A2: 3,
    B1: list('=REDUCE(A1,SEQUENCE(50),LAMBDA(a,b,MIN(a,A2)))'),
    B2: list('=REDUCE(A1,SEQUENCE(4),LAMBDA(a,b,a+b))'),
    B4: list('=SCAN(A1,SEQUENCE(3),LAMBDA(a,b,MIN(a,A2)))'),
    C4: list('=MAP(SEQUENCE(3),LAMBDA(x,REDUCE(0,SEQUENCE(300),LAMBDA(a,b,a+b*A2))))'),
  })
  expect(made.values('B1', 'B2', 'B4', 'B6', 'C4', 'C6')).toEqual([3, 20, 3, 3, 135_450, 135_450])
  made.type({ A2: 4 })
  expect(made.values('B1', 'B6', 'C6')).toEqual([4, 4, 180_600])
})
