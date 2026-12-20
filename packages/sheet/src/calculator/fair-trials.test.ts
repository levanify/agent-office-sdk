import { expect, it } from 'vitest'
import { resultOfFormula } from './worked-workbook.ts'

function* thresholds(name: string) {
  let first = 1
  for (let n = 1; n <= 1000; n++) {
    first /= 2
    if (![10, 49, 64, 65, 67, 100, 127, 128, 250, 500, 999, 1000].includes(n)) continue
    const formula = name + '(' + n + ',0.5,A1)'
    yield { formula, rank: first, expected: 0 }
    yield { formula, rank: first * (1 + Number.EPSILON), expected: 1 }
    yield { formula, rank: first * (1 - Number.EPSILON / 2), expected: 0 }
    yield { formula, rank: first * (n + 1), expected: 1 }
    yield { formula, rank: first * (n + 1) * (1 + Number.EPSILON), expected: 2 }
  }
}

it('N05 keeps inclusive fair-trial probabilities at adjacent binary ranks [cap:FN-BINOM_INV]', () => {
  for (const { formula, rank, expected } of thresholds('BINOM.INV')) expect(resultOfFormula(formula, { A1: rank }), formula).toBe(expected)
})

it('N05 keeps compatibility thresholds exact at adjacent binary ranks [cap:FN-CRITBINOM]', () => {
  for (const { formula, rank, expected } of thresholds('CRITBINOM')) expect(resultOfFormula(formula, { A1: rank }), formula).toBe(expected)
})
