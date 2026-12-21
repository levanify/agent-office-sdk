import { expect, it } from 'vitest'
import { bivariateExamples } from './bivariate-examples.data.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'

const extreme = { A1: 1E200, A2: 2E200, A3: 3E200, B1: 3, B2: 5, B3: 7 }
const offset = { A1: 1E14, A2: 1E14 + 1, A3: 1E14 + 3 }

it('N05 compares PEARSON with exact pairwise differences [cap:FN-PEARSON]', () => {
  for (const [formula, reference] of bivariateExamples.PEARSON) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares COVAR with exact pairwise differences [cap:FN-COVAR]', () => {
  for (const [formula, reference] of bivariateExamples.COVAR) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 compares STEYX with exact pairwise differences [cap:FN-STEYX]', () => {
  for (const [formula, reference] of bivariateExamples.STEYX) {
    const actual = resultOfFormula(formula)
    expect(actual, formula).toBeTypeOf('number')
    expect(Math.abs(Number(actual) - reference), formula).toBeLessThanOrEqual(Math.abs(reference) * 1e-12)
  }
})

it('N05 retains CORREL for observations with extreme scales or offsets [cap:FN-CORREL]', () => {
  expect(resultOfFormula('CORREL(B1:B3,A1:A3)', extreme), 'CORREL').toBeCloseTo(1, 12)
})

it('N05 retains RSQ for observations with extreme scales or offsets [cap:FN-RSQ]', () => {
  expect(resultOfFormula('RSQ(B1:B3,A1:A3)', extreme), 'RSQ').toBeCloseTo(1, 12)
})

it('N05 retains SLOPE for observations with extreme scales or offsets [cap:FN-SLOPE]', () => {
  expect(resultOfFormula('SLOPE(B1:B3,A1:A3)*1E200', extreme), 'SLOPE').toBeCloseTo(2, 12)
})

it('N05 retains INTERCEPT for observations with extreme scales or offsets [cap:FN-INTERCEPT]', () => {
  expect(resultOfFormula('INTERCEPT(B1:B3,A1:A3)', extreme), 'INTERCEPT').toBeCloseTo(1, 12)
})

it('N05 retains FORECAST for observations with extreme scales or offsets [cap:FN-FORECAST]', () => {
  expect(resultOfFormula('FORECAST(5E199,B1:B3,A1:A3)', extreme), 'FORECAST').toBeCloseTo(2, 12)
})

it('N05 retains FORECAST.LINEAR for observations with extreme scales or offsets [cap:FN-FORECAST_LINEAR]', () => {
  expect(resultOfFormula('FORECAST.LINEAR(5E199,B1:B3,A1:A3)', extreme), 'FORECAST.LINEAR').toBeCloseTo(2, 12)
})

it('N05 retains COVARIANCE.P for observations with extreme scales or offsets [cap:FN-COVARIANCE_P]', () => {
  expect(resultOfFormula('COVARIANCE.P(A1:A3,A1:A3)', offset), 'COVARIANCE.P').toBeCloseTo(14 / 9, 12)
})

it('N05 retains COVARIANCE.S for observations with extreme scales or offsets [cap:FN-COVARIANCE_S]', () => {
  expect(resultOfFormula('COVARIANCE.S(A1:A3,A1:A3)', offset), 'COVARIANCE.S').toBeCloseTo(7 / 3, 12)
})

it('N05 checks paired sample boundaries and keeps the smallest residual [cap:FN-PEARSON] [cap:FN-COVAR] [cap:FN-STEYX]', () => {
  for (const name of ['PEARSON', 'COVAR', 'STEYX']) {
    expect(resultOfFormula(name + '(A1:A3)')).toBe('#VALUE!')
    expect(resultOfFormula(name + '(A1:A3,B1:B2)', extreme)).toBe('#N/A')
    expect(resultOfFormula(name + '(A1:A3,B1:B3)', { ...extreme, B2: '=NA()' })).toBe('#N/A')
  }
  expect(resultOfFormula('PEARSON(A1:A2,B1:B2)')).toBe('#N/A')
  expect(resultOfFormula('PEARSON({1,1,1},{1,2,3})')).toBe('#DIV/0!')
  expect(resultOfFormula('STEYX({1,2,3},{1,1,1})')).toBe('#DIV/0!')
  expect(resultOfFormula('STEYX({1,2},{1,2})')).toBe('#DIV/0!')
  expect(resultOfFormula('STEYX({1,1,1},{1,2,3})')).toBe(0)
  expect(resultOfFormula('COVAR(A1:A2,B1:B2)')).toBe('#DIV/0!')
  expect(resultOfFormula('COVAR({-1E308,1E308},{-1,1})/1E308')).toBeCloseTo(1, 13)
  expect(resultOfFormula('PEARSON({1E-200,2E-200,3E-200},{3,2,1})')).toBeCloseTo(-1, 13)
  expect(resultOfFormula('STEYX({1E-200,2E-200,4E-200},{1,2,3})/1E-200')).toBeCloseTo(Math.sqrt(1 / 6), 13)
  expect(resultOfFormula('STEYX({1,2,3.000000001},{1,2,3})*1E9')).toBeCloseTo(Math.sqrt(1 / 6), 6)
})

it('N05 recalculates when both members of a pair become numeric [cap:FN-PEARSON] [cap:FN-COVAR] [cap:FN-STEYX]', () => {
  const cells = worked({
    A1: 1, A2: 2, A3: 3, A4: 4, A5: 5, B1: 2, B2: 4, B3: 6, B4: 'skip', B5: false,
    C1: '=PEARSON(A1:A6,B1:B6)', C2: '=COVAR(A1:A6,B1:B6)', C3: '=STEYX(B1:B6,A1:A6)',
  })
  const read = () => cells.values('C1', 'C2', 'C3')
  expect(read()).toEqual([1, 4 / 3, 0])
  cells.type({ B4: 8 })
  expect(read()).toEqual([1, 2.5, 0])
  cells.type({ A5: '=1/0' })
  expect(read()).toEqual(Array(3).fill('#DIV/0!'))
})
