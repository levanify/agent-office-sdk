import { expect, it } from 'vitest'
import { failuresExamples } from './failures-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares NEGBINOM.DIST with exact negative binomial probabilities [cap:FN-NEGBINOM_DIST]', () => {
  for (const [formula, reference] of failuresExamples['NEGBINOM.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares NEGBINOMDIST with exact negative binomial probabilities [cap:FN-NEGBINOMDIST]', () => {
  for (const [formula, reference] of failuresExamples['NEGBINOMDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks negative binomial boundaries, truncation and error propagation [cap:FN-NEGBINOM_DIST] [cap:FN-NEGBINOMDIST]', () => {
  for (const formula of ['NEGBINOM.DIST(1,2,0.5)', 'NEGBINOMDIST(1,2,0.5,TRUE)', 'NEGBINOMDIST(1,"x",0.5)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['NEGBINOM.DIST(-1,2,0.5,TRUE)', 'NEGBINOMDIST(1,0,0.5)', 'NEGBINOMDIST(1,1,-0.1)', 'NEGBINOM.DIST(1,2,1.1,FALSE)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  for (const formula of ['NEGBINOM.DIST(1,2,1,TRUE)', 'NEGBINOMDIST(0,2,1)']) expect(resultOfFormula(formula), formula).toBe(1)
  for (const formula of ['NEGBINOM.DIST(1,2,0,TRUE)', 'NEGBINOMDIST(1,2,0)', 'NEGBINOMDIST(1,2,1)']) expect(resultOfFormula(formula), formula).toBe(0)
  expect(resultOfFormula('NEGBINOM.DIST(NA(),2,0.5,TRUE)')).toBe('#N/A')
  expect(resultOfFormula('NEGBINOMDIST(1.8,2.4,"0.5")')).toBeCloseTo(0.25, 13)
  expect(resultOfFormula('NEGBINOM.DIST(1.8,2.4,0.5,TRUE)')).toBeCloseTo(0.5, 13)
  expect(resultOfFormula('NEGBINOM.DIST(0,1E10,0.9999999999,TRUE)')).toBeCloseTo(0.3678794411530483, 13)
})

it('N12 recalculates failure counts at both endpoints [cap:FN-NEGBINOM_DIST] [cap:FN-NEGBINOMDIST]', () => {
  const book = worked({ A1: 0.5, A2: 0, B1: '=NEGBINOM.DIST(1,2,A1:A2,TRUE)', C1: '=NEGBINOMDIST(1,2,A1:A2)' })
  expect(book.values('B1', 'C1', 'B2', 'C2')).toEqual([expect.closeTo(0.5, 13), expect.closeTo(0.25, 13), 0, 0])
  book.type({ A1: 1, A2: -1 })
  expect(book.values('B1', 'C1', 'B2', 'C2')).toEqual([1, 0, '#NUM!', '#NUM!'])
})
