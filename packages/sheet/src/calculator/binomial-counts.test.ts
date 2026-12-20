import { expect, it } from 'vitest'
import { binomialExamples } from './binomial-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares BINOM.DIST with independent rational binomial sums [cap:FN-BINOM_DIST]', () => {
  for (const [formula, reference] of binomialExamples['BINOM.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares BINOMDIST with independent rational binomial sums [cap:FN-BINOMDIST]', () => {
  for (const [formula, reference] of binomialExamples['BINOMDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares BINOM.DIST.RANGE with independent rational binomial sums [cap:FN-BINOM_DIST_RANGE]', () => {
  for (const [formula, reference] of binomialExamples['BINOM.DIST.RANGE']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks binomial count boundaries and degenerate distributions [cap:FN-BINOM_DIST] [cap:FN-BINOMDIST] [cap:FN-BINOM_DIST_RANGE]', () => {
  for (const formula of ['BINOM.DIST(1,2,0.5)', 'BINOMDIST("x",2,0.5,TRUE)', 'BINOM.DIST.RANGE(1,2)', 'BINOM.DIST.RANGE(1,"x",1)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['BINOM.DIST(-1,1,0.5,TRUE)', 'BINOMDIST(2,1,0.5,FALSE)', 'BINOMDIST(1,2,-0.1,TRUE)', 'BINOM.DIST(1,2,1.1,FALSE)', 'BINOM.DIST.RANGE(2,0.5,1,0)', 'BINOM.DIST.RANGE(2,0.5,1,3)', 'BINOM.DIST.RANGE(-1,0.5,0)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  for (const formula of ['BINOM.DIST(0,0,0.4,FALSE)', 'BINOMDIST(1,4,0,TRUE)', 'BINOM.DIST.RANGE(4,1,2,4)', 'BINOM.DIST.RANGE(0,0,0)', 'BINOM.DIST.RANGE(9,0.5,0,9)']) expect(resultOfFormula(formula), formula).toBe(1)
  for (const formula of ['BINOM.DIST(0,4,1,TRUE)', 'BINOMDIST(1,4,0,FALSE)', 'BINOM.DIST.RANGE(4,1,2,3)', 'BINOM.DIST.RANGE(4,0,1,4)']) expect(resultOfFormula(formula), formula).toBe(0)
  expect(resultOfFormula('BINOM.DIST(NA(),2,1,TRUE)')).toBe('#N/A')
  expect(resultOfFormula('BINOMDIST(2.7,4.2,"0.5",TRUE)')).toBeCloseTo(0.6875, 13)
  expect(resultOfFormula('BINOM.DIST.RANGE(4.9,0.5,1.1,3.2)')).toBeCloseTo(0.875, 13)
  expect(resultOfFormula('BINOM.DIST(0,1E10,1E-10,FALSE)')).toBeCloseTo(0.3678794411530483, 13)
  expect(resultOfFormula('BINOM.DIST(50000000,100000000,0.5,FALSE)*10000')).toBeCloseTo(0.797884558808154, 12)
})

it('N12 updates binomial mass, cumulative and interval arrays across endpoints [cap:FN-BINOM_DIST] [cap:FN-BINOMDIST] [cap:FN-BINOM_DIST_RANGE]', () => {
  const book = worked({ A1: 0.5, A2: 0, B1: '=BINOM.DIST(2,4,A1:A2,FALSE)', C1: '=BINOMDIST(2,4,A1:A2,TRUE)', D1: '=BINOM.DIST.RANGE(4,A1:A2,1,3)' })
  expect(book.values('B1', 'C1', 'D1')).toEqual([expect.closeTo(0.375, 13), expect.closeTo(0.6875, 13), expect.closeTo(0.875, 13)])
  expect(book.values('B2', 'C2', 'D2')).toEqual([0, 1, 0])
  book.type({ A1: 1, A2: -1 })
  expect(book.values('B1', 'C1', 'D1')).toEqual([0, 0, 0])
  expect(book.values('B2', 'C2', 'D2')).toEqual(Array(3).fill('#NUM!'))
})
