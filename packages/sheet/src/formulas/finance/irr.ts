import { defineFunction } from '../../values/define-function.ts'
import { rateOfReturn } from '../../values/cash-flows.ts'
import { numbersIn } from '../../values/samples.ts'
import { failures, Range } from '../../values/value.ts'

export const irr = defineFunction({
  name: 'IRR',
  takes: ['values', 'number?'],
  errors: 'passed',
  calculate: (desk, flows, guess = 0.1) => {
    const found = numbersIn(desk, [flows])
    if ('error' in found) return flows instanceof Range ? failures.value : found
    return guess <= -1 ? failures.value : (rateOfReturn(desk, found, guess) ?? failures.number)
  },
})
