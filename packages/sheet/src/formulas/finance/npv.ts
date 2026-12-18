import { defineFunction } from '../../values/define-function.ts'
import { worthNow } from '../../values/cash-flows.ts'
import { numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const npv = defineFunction({
  name: 'NPV', takes: ['number', 'values*'], errors: 'passed',
  calculate: (desk, rate, flows) => {
    const found = numbersIn(desk, flows)
    if ('error' in found) return found
    const worth = rate === -1 ? Number.NaN : worthNow([0, ...found], rate)
    return Number.isFinite(worth) ? worth : failures.zero
  },
})
