import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'

export const ispmt = defineFunction({
  name: 'ISPMT', takes: ['strict', 'strict', 'strict', 'strict'], errors: 'passed',
  calculate: (_, rate, period, periods, present) => {
    if (periods === 0) return failures.zero
    const difference = period - periods
    const fraction = Number.isFinite(difference) ? difference / periods : period / periods - 1
    return orNumberError(rate * present * fraction)
  },
})
