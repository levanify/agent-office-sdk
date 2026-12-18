import { defineFunction } from '../../values/define-function.ts'
import { rateOfReturn } from '../../values/cash-flows.ts'
import { numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const irr = defineFunction({
  name: 'IRR', takes: ['values', 'number?'], errors: 'passed',
  calculate: (desk, flows, guess = 0.1) => {
    const found = numbersIn(desk, [flows])
    return 'error' in found ? found : guess <= -1 ? failures.value : rateOfReturn(found, guess) ?? failures.number
  },
})
