import { exponent, logarithm } from '@office/core'
import { inverseBetaLogOdds } from '../../values/beta-probability.ts'
import { defineFunction } from '../../values/define-function.ts'
import { sampleSpread } from '../../values/sample-spread.ts'
import { numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const marginoferror = defineFunction({
  name: 'MARGINOFERROR', takes: ['values', 'number'], errors: 'passed',
  calculate: (desk, sample, confidence) => {
    if (confidence <= 0 || confidence >= 1) return failures.number
    const values = numbersIn(desk, [sample])
    if ('error' in values) return values
    const n = values.length
    if (n < 2) return failures.zero
    const { scale, squares } = sampleSpread(values)
    if (squares === 0) return failures.number
    const odds = inverseBetaLogOdds(desk, confidence, 0.5, (n - 1) / 2)
    return typeof odds === 'number' ? exponent(logarithm(scale) + (logarithm(squares / n) + odds) / 2) : odds
  },
})
