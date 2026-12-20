import { expect, it } from 'vitest'
import { probExamples } from './prob-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares PROB with enumerated point and interval frequencies [cap:FN-PROB]', () => {
  for (const [formula, reference] of probExamples.PROB) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
  expect(resultOfFormula('PROB(SEQUENCE(10000),SEQUENCE(10000,1,1,0)/10000,3001,8000)')).toBe(0.5)
  expect(resultOfFormula('PROB({1,2,3},{0.5,0.5,1E-25},3)')).toBe(1e-25)
})

it('N05 checks probability boundaries and every weight outside the interval [cap:FN-PROB]', () => {
  for (const args of ['(1)', '(1,1,1,1,1)', '(1,1,"x")']) expect(resultOfFormula('PROB' + args), args).toBe('#VALUE!')
  for (const args of ['({1,2},{1,0},1)', '({1,2},{0.1,0.2},1)', '({1,2},{-0.1,1.1},2)']) expect(resultOfFormula('PROB' + args), args).toBe('#NUM!')
  expect(resultOfFormula('PROB({0,1},1,1)')).toBe('#N/A')
  expect(resultOfFormula('PROB({1,2},1/0,1)')).toBe('#DIV/0!')
  expect(resultOfFormula('PROB({1,TRUE,2},{0.25,0.5,0.75},"1",2)')).toBe(1)
})

it('N12 broadcasts PROB limits and recalculates dependent cells when weights change [cap:FN-PROB]', () => {
  const book = worked({ A1: 1, A2: 2, B1: 0.25, B2: 0.75, C1: 1, C2: 2, D1: '=PROB(A1:A3,B1:B3,C1:C2)', E1: '=D2-D1' })
  expect(book.values('D1', 'D2', 'E1')).toEqual([0.25, 0.75, 0.5])
  book.type({ B2: 0.5 })
  expect(book.values('D1', 'D2', 'E1')).toEqual(['#NUM!', '#NUM!', '#NUM!'])
  book.type({ A3: 1, B3: 0.25 })
  expect(book.values('D1', 'D2', 'E1')).toEqual([0.5, 0.5, 0])
})
