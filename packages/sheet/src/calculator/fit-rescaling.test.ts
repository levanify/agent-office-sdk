import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

it('N05 restores the finite ratio of two very large scales [cap:FN-SLOPE]', () => {
  const samples = { A1: 0, A2: 1.5E308, A3: 1.5E307, B1: 0, B2: 1.5E308, B3: -1.5E308 }
  expect(resultOfFormula('SLOPE(B1:B3,A1:A3)', samples), 'SLOPE').toBeCloseTo(135 / 91, 13)
})

it('N05 preserves a representable intercept beyond the scale of the observed changes [cap:FN-INTERCEPT]', () => {
  const observations = { A1: 2, A2: 1, B1: -1E308, B2: 0 }
  expect(resultOfFormula('INTERCEPT(B1:B2,A1:A2)/1E308', observations), 'INTERCEPT').toBe(1)
})

it('N05 cancels the origin before rescaling finite forecasts [cap:FN-FORECAST] [cap:FN-FORECAST_LINEAR]', () => {
  const observations = { A1: 0, A2: 5E307, B1: -1E308, B2: 0 }
  for (const name of ['FORECAST', 'FORECAST.LINEAR']) {
    expect(resultOfFormula(name + '(1E308,B1:B2,A1:A2)/1E308', observations), name).toBe(1)
    expect(resultOfFormula(name + '(1.5E308,B1:B2,A1:A2)', observations), name).toBe('#NUM!')
  }
})
