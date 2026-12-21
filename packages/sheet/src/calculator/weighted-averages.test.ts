import { expect, it } from 'vitest'
import { weightedExamples } from './weighted-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares AVERAGE.WEIGHTED against rational means through underflow and cancellation [cap:FN-AVERAGE_WEIGHTED]', () => {
  for (const [formula, reference] of weightedExamples['AVERAGE.WEIGHTED']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
  expect(resultOfFormula('AVERAGE.WEIGHTED(SEQUENCE(10000),SEQUENCE(10000))')).toBe(6667)
})

it('N05 checks weighted average boundaries for weights, errors, shape and arity [cap:FN-AVERAGE_WEIGHTED]', () => {
  for (const args of ['(1)', '(1,2,3)', '()']) expect(resultOfFormula('AVERAGE.WEIGHTED' + args), args).toBe('#VALUE!')
  expect(resultOfFormula('AVERAGE.WEIGHTED(1,0,2,0)')).toBe('#DIV/0!')
  expect(resultOfFormula('AVERAGE.WEIGHTED(1,5,2,-1)')).toBe('#NUM!')
  expect(resultOfFormula('AVERAGE.WEIGHTED({1,2},{1;2})')).toBe('#N/A')
  expect(resultOfFormula('AVERAGE.WEIGHTED({1,2},1)')).toBe('#N/A')
  expect(resultOfFormula('AVERAGE.WEIGHTED(1,1,NA(),0)')).toBe('#N/A')
  expect(resultOfFormula('AVERAGE.WEIGHTED({1,"x",TRUE,2},{1,10,1,3})')).toBe(1.75)
})

it('N02 updates a weighted mean and its dependent when an invalid weight is repaired [cap:FN-AVERAGE_WEIGHTED]', () => {
  const book = worked({ A1: 2, A2: 4, B1: 1, B2: 3, C1: '=AVERAGE.WEIGHTED(A1:A3,B1:B3)', C2: '=C1*2' })
  expect(book.values('C1', 'C2')).toEqual([3.5, 7])
  book.type({ B2: -1 })
  expect(book.values('C1', 'C2')).toEqual(['#NUM!', '#NUM!'])
  book.type({ A3: 9, B3: 2, B2: 1 })
  expect(book.values('C1', 'C2')).toEqual([6, 12])
})
