import { expect, it } from 'vitest'
import { tcurveExamples } from './tcurve-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares T.DIST with finite integral and trigonometric references [cap:FN-T_DIST]', () => {
  for (const [formula, reference] of tcurveExamples['T.DIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares T.DIST.RT with finite integral and trigonometric references [cap:FN-T_DIST_RT]', () => {
  for (const [formula, reference] of tcurveExamples['T.DIST.RT']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares T.DIST.2T with finite integral and trigonometric references [cap:FN-T_DIST_2T]', () => {
  for (const [formula, reference] of tcurveExamples['T.DIST.2T']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 compares TDIST with finite integral and trigonometric references [cap:FN-TDIST]', () => {
  for (const [formula, reference] of tcurveExamples['TDIST']) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(reference * 1e-12)
  }
})

it('N05 checks signed Student boundaries, tail selection and truncation [cap:FN-T_DIST] [cap:FN-T_DIST_RT] [cap:FN-T_DIST_2T] [cap:FN-TDIST]', () => {
  for (const formula of ['T.DIST(1,2)', 'TDIST(1,2)', 'T.DIST.RT("x",2)', 'T.DIST.2T(1,2,1)']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['T.DIST(1,0,TRUE)', 'T.DIST.RT(1,-1)', 'T.DIST.2T(-1,2)', 'TDIST(-1,2,1)', 'TDIST(1,2,0)', 'TDIST(1,2,3)', 'T.DIST.2T(1,0.9)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('T.DIST(NA(),2,TRUE)')).toBe('#N/A')
  expect(resultOfFormula('TDIST("1",1.9,2.9)')).toBeCloseTo(0.5, 13)
  expect(resultOfFormula('T.DIST.RT(1E300,1)*1E300')).toBeCloseTo(1 / Math.PI, 12)
  expect(resultOfFormula('T.DIST(0,1E10,FALSE)')).toBeCloseTo(0.3989422803914591, 12)
})

it('N12 updates Student t tails as signed inputs cross zero [cap:FN-T_DIST] [cap:FN-T_DIST_RT] [cap:FN-T_DIST_2T] [cap:FN-TDIST]', () => {
  const book = worked({ A1: 0, A2: 1, B1: '=T.DIST(A1:A2,1,TRUE)', C1: '=T.DIST.RT(A1:A2,1)', D1: '=T.DIST.2T(A1:A2,1)', E1: '=TDIST(A1:A2,1,2)' })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual([0.5, 0.5, 1, 1])
  expect(book.values('B2', 'C2', 'D2', 'E2')).toEqual([expect.closeTo(0.75, 13), expect.closeTo(0.25, 13), expect.closeTo(0.5, 13), expect.closeTo(0.5, 13)])
  book.type({ A1: -1 })
  expect(book.values('B1', 'C1', 'D1', 'E1')).toEqual([expect.closeTo(0.25, 13), expect.closeTo(0.75, 13), '#NUM!', '#NUM!'])
})
