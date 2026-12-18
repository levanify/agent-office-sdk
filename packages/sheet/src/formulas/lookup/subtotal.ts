import { countedIn, rangesOf } from '../../values/counted-cells.ts'
import { defineFunction } from '../../values/define-function.ts'
import { summaryOf } from '../../values/summaries.ts'
import { failures } from '../../values/value.ts'

export const subtotal = defineFunction({
  name: 'SUBTOTAL', takes: ['number', 'values*'], least: 2, errors: 'swallowed', asks: ['rows shown'],
  calculate: (desk, code, inputs) => {
    const whole = Math.trunc(code), hidden = whole > 100, which = hidden ? whole - 100 : whole, ranges = rangesOf(inputs)
    if (which < 1 || which > 11) return failures.value
    return 'error' in ranges ? ranges : summaryOf(which, countedIn(desk, ranges, { totals: true, hidden, filtered: 'yes', errors: false }))
  },
})
