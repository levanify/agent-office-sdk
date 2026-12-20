import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

it('N05 preserves the small decimal complement of an upper chi-square rank [cap:FN-CHIINV] [cap:FN-CHISQ_INV_RT]', () => {
  for (const name of ['CHIINV', 'CHISQ.INV.RT']) {
    expect(resultOfFormula(name + '(0.999999999999999,2)*1E15'), name).toBeCloseTo(2, 12)
    expect(resultOfFormula(name + '(0.999999999999,2)*1E12'), name).toBeCloseTo(2.000000000001, 12)
  }
})

it('N05 preserves logarithmic quantiles at the last decimal probability [cap:FN-GAMMA_INV] [cap:FN-GAMMAINV] [cap:FN-CHISQ_INV]', () => {
  for (const name of ['GAMMA.INV', 'GAMMAINV']) {
    expect(resultOfFormula(name + '(0.999999999999999,1,1)'), name).toBeCloseTo(34.538776394910684, 11)
  }
  expect(resultOfFormula('CHISQ.INV(0.999999999999999,2)')).toBeCloseTo(69.07755278982137, 11)
})

it('N05 retains a computed rank between the last decimal input and one [cap:FN-CHIINV] [cap:FN-CHISQ_INV_RT] [cap:FN-GAMMA_INV] [cap:FN-GAMMAINV] [cap:FN-CHISQ_INV]', () => {
  for (const name of ['CHIINV', 'CHISQ.INV.RT']) expect(resultOfFormula(name + '(1-1/2^53,2)*2^52'), name).toBeCloseTo(1, 12)
  for (const name of ['GAMMA.INV', 'GAMMAINV']) expect(resultOfFormula(name + '(1-1/2^53,1,1)'), name).toBeCloseTo(36.7368005696771, 11)
  expect(resultOfFormula('CHISQ.INV(1-1/2^53,2)')).toBeCloseTo(73.4736011393542, 11)
})
