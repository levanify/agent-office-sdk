import { expect, it } from 'vitest'
import { arrivalExamples } from './arrival-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares POISSON with direct Poisson sums and half-shape identities [cap:FN-POISSON]', () => {
  for (const [formula, reference] of arrivalExamples['POISSON']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares POISSON.DIST with direct Poisson sums and half-shape identities [cap:FN-POISSON_DIST]', () => {
  for (const [formula, reference] of arrivalExamples['POISSON.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares GAMMADIST with direct Poisson sums and half-shape identities [cap:FN-GAMMADIST]', () => {
  for (const [formula, reference] of arrivalExamples['GAMMADIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares GAMMA.DIST with direct Poisson sums and half-shape identities [cap:FN-GAMMA_DIST]', () => {
  for (const [formula, reference] of arrivalExamples['GAMMA.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks event count and distribution boundaries [cap:FN-POISSON] [cap:FN-POISSON_DIST] [cap:FN-GAMMADIST] [cap:FN-GAMMA_DIST]', () => {
  for (const formula of ['POISSON(2,3)', 'POISSON.DIST("bad",1,TRUE)', 'GAMMADIST(2,1,1)', 'GAMMA.DIST(0,2,"bad",FALSE)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['POISSON(-1,1,TRUE)', 'POISSON.DIST(1,-1,FALSE)', 'GAMMADIST(0,0,1,FALSE)', 'GAMMA.DIST(-1,1,1,TRUE)', 'GAMMA.DIST(1,1,-2,FALSE)', 'GAMMA.DIST(0,0.5,1,FALSE)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('POISSON(A1,0,TRUE)')).toBe(1)
  expect(resultOfFormula('POISSON.DIST(NA(),0,FALSE)')).toBe('#N/A')
  expect(resultOfFormula('GAMMADIST(1,2,1,NA())')).toBe('#N/A')
  expect(resultOfFormula('GAMMA.DIST("2",1,2,TRUE)')).toBeCloseTo(0.6321205588285577, 14)
  expect(resultOfFormula('POISSON.DIST(1E100,1,TRUE)')).toBe(1)
  expect(resultOfFormula('POISSON(1,1E100,FALSE)')).toBe(0)
  expect(resultOfFormula('GAMMA.DIST(1E100,1E100,1,TRUE)')).toBeCloseTo(0.5, 13)
  expect(resultOfFormula('GAMMA.DIST(1E-200,0.5,1E200,TRUE)*1E200')).toBeCloseTo(1.1283791670955126, 12)
  expect(resultOfFormula('GAMMA.DIST(1E-200,0.5,1E200,FALSE)')).toBeCloseTo(0.5641895835477563, 12)
})

it('N12 updates complementary gamma and event probabilities on a spilled range [cap:FN-POISSON] [cap:FN-POISSON_DIST] [cap:FN-GAMMADIST] [cap:FN-GAMMA_DIST]', () => {
  const book = worked({
    A1: 0.5, A2: 2, B1: '=GAMMA.DIST(A1:A2,3,1,TRUE)', C1: '=POISSON.DIST(2,A1:A2,TRUE)',
    D1: '=GAMMADIST(A1:A2,3,1,FALSE)', E1: '=POISSON(2,A1:A2,FALSE)', F1: '=B1#+C1#',
  })
  expect(book.values('F1', 'F2')).toEqual([expect.closeTo(1, 13), expect.closeTo(1, 13)])
  expect(book.values('D1', 'D2')).toEqual([expect.closeTo(0.07581633246407918, 13), expect.closeTo(0.2706705664732254, 13)])
  book.type({ A1: -1, A2: 0 })
  expect(book.values('B1', 'C1', 'D1', 'E1', 'F1')).toEqual(Array(5).fill('#NUM!'))
  expect(book.values('B2', 'C2', 'D2', 'E2', 'F2')).toEqual([0, 1, 0, 0, 1])
})
