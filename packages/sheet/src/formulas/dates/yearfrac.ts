import { dayGiven } from '../../values/calendar.ts'
import { basisFrom, yearFraction } from '../../values/day-count.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const yearfrac = defineFunction({
  name: 'YEARFRAC', takes: ['strict', 'strict', 'strict?'], errors: 'passed',
  calculate: (desk, start, end, how) => {
    const from = dayGiven(desk, start), to = dayGiven(desk, end), basis = basisFrom(how)
    return 'error' in from ? from : 'error' in to ? to : basis === undefined ? failures.number : yearFraction(from, to, basis)
  },
})
