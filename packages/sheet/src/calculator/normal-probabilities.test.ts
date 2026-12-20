import { expect, it } from 'vitest'
import { normalExamples } from './normal-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

it('N05 compares GAUSS with independent normal references [cap:FN-GAUSS]', () => {
  for (const [formula, reference] of normalExamples.GAUSS) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares PHI with independent normal references [cap:FN-PHI]', () => {
  for (const [formula, reference] of normalExamples.PHI) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares STANDARDIZE with independent normal references [cap:FN-STANDARDIZE]', () => {
  for (const [formula, reference] of normalExamples.STANDARDIZE) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares NORMDIST with independent normal references [cap:FN-NORMDIST]', () => {
  for (const [formula, reference] of normalExamples.NORMDIST) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares NORMINV with independent normal references [cap:FN-NORMINV]', () => {
  for (const [formula, reference] of normalExamples.NORMINV) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares NORMSINV with independent normal references [cap:FN-NORMSINV]', () => {
  for (const [formula, reference] of normalExamples.NORMSINV) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 scales an overflowing observation difference before computing the normal probability [cap:FN-NORM_DIST] [cap:FN-NORMDIST] [cap:FN-STANDARDIZE]', () => {
  for (const name of ['NORM.DIST', 'NORMDIST']) {
    expect(resultOfFormula(name + '(1E308,-1E308,1E308,TRUE)'), name).toBeCloseTo(0.9772498680518208, 13)
    expect(resultOfFormula(name + '(-1E308,1E308,1E308,TRUE)')).toBeCloseTo(0.0227501319481792, 13)
    expect(resultOfFormula(name + '(1E308,-1E308,1E308,FALSE)*1E308')).toBeCloseTo(0.05399096651318806, 13)
  }
  expect(resultOfFormula('STANDARDIZE(1E308,-1E308,0.1)')).toBe('#NUM!')
})

it('N05 retains representable normal quantiles at opposing scales [cap:FN-NORM_INV] [cap:FN-NORMINV]', () => {
  for (const name of ['NORM.INV', 'NORMINV']) {
    expect(resultOfFormula(name + '(0.975,-1E308,1E308)/1E308'), name).toBeCloseTo(0.9599639845400534, 13)
    expect(resultOfFormula(name + '(0.025,1E308,1E308)/1E308')).toBeCloseTo(-0.9599639845400534, 13)
    expect(resultOfFormula(name + '(0.975,1E308,1E308)')).toBe('#NUM!')
  }
})

it('N05 checks normal function boundaries [cap:FN-GAUSS] [cap:FN-PHI] [cap:FN-STANDARDIZE] [cap:FN-NORMDIST] [cap:FN-NORMINV] [cap:FN-NORMSINV]', () => {
  for (const formula of ['GAUSS()', 'PHI(1,2)', 'STANDARDIZE(1,0)', 'NORMDIST(1,0,1)', 'NORMINV(1,2)', 'NORMSINV()', 'GAUSS("x")', 'PHI("x")']) expect(resultOfFormula(formula), formula).toBe('#VALUE!')
  for (const formula of ['STANDARDIZE(1,0,0)', 'STANDARDIZE(1,0,-1)', 'NORMDIST(1,0,0,TRUE)', 'NORMINV(0,0,1)', 'NORMINV(1,0,1)', 'NORMINV(0.6,0,-1)', 'NORMSINV(0)', 'NORMSINV(1)']) expect(resultOfFormula(formula), formula).toBe('#NUM!')
  expect(resultOfFormula('GAUSS(A1)')).toBe(0)
  expect(resultOfFormula('PHI(TRUE)')).toBe(resultOfFormula('PHI(1)'))
  expect(resultOfFormula('NORMSINV("0.5")')).toBe(0)
  expect(resultOfFormula('NORMDIST(1,0,1,NA())')).toBe('#N/A')
})

it('N12 updates normal functions and compatibility names after a spill source edit [cap:FN-GAUSS] [cap:FN-PHI] [cap:FN-STANDARDIZE] [cap:FN-NORMDIST] [cap:FN-NORMINV] [cap:FN-NORMSINV]', () => {
  const cells = worked({ A1: 0.5, A2: 0.25, B1: '=GAUSS(A1:A2)', C1: '=PHI(A1:A2)', D1: '=STANDARDIZE(A1:A2,0,2)', E1: '=NORMDIST(A1:A2,0,1,TRUE)', F1: '=NORMINV(A1:A2,0,1)', G1: '=NORMSINV(A1:A2)' })
  expect(cells.values('D1', 'F1', 'G1')).toEqual([0.25, 0, 0])
  cells.type({ A1: 0.25 })
  expect(cells.values('B1', 'C1', 'D1', 'E1', 'F1', 'G1')).toEqual(cells.values('B2', 'C2', 'D2', 'E2', 'F2', 'G2'))
})
