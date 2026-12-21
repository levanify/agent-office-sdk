import { defineFunction } from '../../values/define-function.ts'
import { datedFlows, datedRateOfReturn } from '../../values/cash-flows.ts'
import { failures } from '../../values/value.ts'

export const xirr = defineFunction({
  name: 'XIRR',
  takes: ['array', 'array', 'strict??'],
  errors: 'passed',
  calculate: (desk, values, dates, guess = 0.1) => {
    desk.spend(values.rows * values.columns + dates.rows * dates.columns)
    const flows = datedFlows(desk, values, dates, 'count as zero')
    return 'error' in flows
      ? flows
      : values.rows * values.columns === 1
        ? failures.missing
        : (datedRateOfReturn(desk, flows, guess) ?? failures.number)
  },
})
