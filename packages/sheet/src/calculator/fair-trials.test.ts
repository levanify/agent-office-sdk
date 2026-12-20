import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

function checkThresholds(name: string) {
  let first = 1
  for (let n = 1; n <= 1000; n++) {
    first /= 2
    if (![10, 49, 64, 65, 67, 100, 127, 128, 250, 500, 999, 1000].includes(n)) continue
    const formula = name + '(' + n + ',0.5,A1)'
    expect(resultOfFormula(formula, { A1: first }), formula).toBe(0)
    expect(resultOfFormula(formula, { A1: first * (1 + Number.EPSILON) }), formula).toBe(1)
    expect(resultOfFormula(formula, { A1: first * (1 - Number.EPSILON / 2) }), formula).toBe(0)
    expect(resultOfFormula(formula, { A1: first * (n + 1) }), formula).toBe(1)
    expect(resultOfFormula(formula, { A1: first * (n + 1) * (1 + Number.EPSILON) }), formula).toBe(2)
  }
}

it('N05 keeps inclusive fair-trial probabilities at adjacent binary ranks [cap:FN-BINOM_INV]', () => {
  checkThresholds('BINOM.INV')
})

it('N05 keeps compatibility thresholds exact at adjacent binary ranks [cap:FN-CRITBINOM]', () => {
  checkThresholds('CRITBINOM')
})
