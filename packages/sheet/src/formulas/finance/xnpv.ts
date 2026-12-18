import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { datedFlows, worthOnFirstDay } from '../../values/cash-flows.ts'
import { failures } from '../../values/value.ts'

export const xnpv = defineFunction({
  name: 'XNPV', takes: ['strict', 'array', 'array'], errors: 'passed',
  calculate: (desk, rate, values, dates) => {
    const flows = datedFlows(desk, values, dates, 'are refused')
    return 'error' in flows ? flows : rate <= 0 ? failures.number : orNumberError(worthOnFirstDay(flows, rate))
  },
})
