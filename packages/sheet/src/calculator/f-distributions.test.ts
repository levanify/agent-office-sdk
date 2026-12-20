import { expect, it } from 'vitest'
import { fcurveExamples } from './fcurve-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares F.DIST with exact rational F curves and arctangents [cap:FN-F_DIST]', () => {
  for (const [formula, reference] of fcurveExamples['F.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares F.DIST.RT with exact rational F curves and arctangents [cap:FN-F_DIST_RT]', () => {
  for (const [formula, reference] of fcurveExamples['F.DIST.RT']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares FDIST with exact rational F curves and arctangents [cap:FN-FDIST]', () => {
  for (const [formula, reference] of fcurveExamples['FDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks variance ratio boundaries, singularities and truncation [cap:FN-F_DIST] [cap:FN-F_DIST_RT] [cap:FN-FDIST]', () => {
  for (const formula of ['F.DIST(1,2,2)', 'FDIST(1,2,2,TRUE)', 'F.DIST.RT(1,"x",2)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['F.DIST(-1,2,2,TRUE)', 'FDIST(-1,2,2)', 'F.DIST.RT(1,0,2)', 'F.DIST(1,2,0.9,FALSE)', 'F.DIST(0,1,3,FALSE)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('F.DIST(NA(),2,2,TRUE)')).toBe('#N/A')
  expect(resultOfFormula('F.DIST(0,2,3,FALSE)')).toBe(1)
  expect(resultOfFormula('F.DIST(0,3,2,FALSE)')).toBe(0)
  expect(resultOfFormula('FDIST("1",2.9,2.1)')).toBe(0.5)
  expect(resultOfFormula('F.DIST.RT(1E308,2,2)*1E308')).toBeCloseTo(1, 12)
  expect(resultOfFormula('F.DIST(1E-300,2,2,FALSE)')).toBeCloseTo(1, 12)
})

it('N12 updates left and right F tails across a column of ratios [cap:FN-F_DIST] [cap:FN-F_DIST_RT] [cap:FN-FDIST]', () => {
  const book = worked({ A1: 0, A2: 1, B1: '=F.DIST(A1:A2,2,2,TRUE)', C1: '=F.DIST.RT(A1:A2,2,2)', D1: '=FDIST(A1:A2,2,2)' })
  expect(book.values('B1', 'C1', 'D1', 'B2', 'C2', 'D2')).toEqual([0, 1, 1, 0.5, 0.5, 0.5])
  book.type({ A1: 3, A2: -1 })
  expect(book.values('B1', 'C1', 'D1')).toEqual([expect.closeTo(0.75, 13), expect.closeTo(0.25, 13), expect.closeTo(0.25, 13)])
  expect(book.values('B2', 'C2', 'D2')).toEqual(Array(3).fill('#NUM!'))
})
