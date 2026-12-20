import { expect, it } from 'vitest'
import { chiExamples } from './chi-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares CHISQ.DIST against independent chi-square tail references [cap:FN-CHISQ_DIST]', () => {
  for (const [formula, reference] of chiExamples['CHISQ.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CHISQ.DIST.RT against independent chi-square tail references [cap:FN-CHISQ_DIST_RT]', () => {
  for (const [formula, reference] of chiExamples['CHISQ.DIST.RT']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares CHIDIST against independent chi-square tail references [cap:FN-CHIDIST]', () => {
  for (const [formula, reference] of chiExamples['CHIDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 checks chi-square boundaries and preserves a nonzero right tail [cap:FN-CHISQ_DIST] [cap:FN-CHISQ_DIST_RT] [cap:FN-CHIDIST]', () => {
  for (const formula of ['CHISQ.DIST(0,2)', 'CHISQ.DIST.RT(2,"x")', 'CHIDIST(1,2,3)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['CHISQ.DIST(-1,1,TRUE)', 'CHISQ.DIST.RT(1,0.9)', 'CHIDIST(1,10000000001)', 'CHISQ.DIST(0,1,FALSE)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('CHISQ.DIST(A1,2,FALSE)')).toBe(0.5)
  expect(resultOfFormula('CHISQ.DIST.RT("0",2)')).toBe(1)
  expect(resultOfFormula('CHIDIST(NA(),2)')).toBe('#N/A')
  expect(resultOfFormula('CHISQ.DIST(1E10,1E10,TRUE)+CHIDIST(1E10,1E10)')).toBeCloseTo(1, 13)
  expect(resultOfFormula('CHISQ.DIST(100,2,TRUE)')).toBe(1)
  expect(resultOfFormula('CHISQ.DIST.RT(100,2)*1E22')).toBeCloseTo(1.9287498479639178, 12)
})

it('N12 follows chi-square probabilities across an edited spill [cap:FN-CHISQ_DIST] [cap:FN-CHISQ_DIST_RT] [cap:FN-CHIDIST]', () => {
  const book = worked({
    A1: 0, A2: 2, B1: '=CHISQ.DIST(A1:A2,2,TRUE)', C1: '=CHISQ.DIST.RT(A1:A2,2)', D1: '=CHIDIST(A1:A2,2)', E1: '=B1#+C1#',
  })
  expect(book.values('B1', 'C1', 'D1', 'E1', 'E2')).toEqual([0, 1, 1, 1, expect.closeTo(1, 13)])
  book.type({ A1: -1, A2: 0 })
  expect(book.values('B1', 'C1', 'D1', 'B2', 'C2', 'D2')).toEqual(['#NUM!', '#NUM!', '#NUM!', 0, 1, 1])
})
