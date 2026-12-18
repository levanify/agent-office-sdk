import { defineFunction } from '../../values/define-function.ts'
import { isPeriodOf, orNumberError, principalIn } from '../../values/annuity.ts'
import { failures } from '../../values/value.ts'

export const ppmt = defineFunction({
  name: 'PPMT', takes: ['number', 'number', 'number', 'number', 'number?', 'number?'], errors: 'passed',
  calculate: (_, rate, period, periods, present, future = 0, atStart = 0) => {
    const annuity = { rate, periods, present, future, atStart }
    return isPeriodOf(period, annuity) ? orNumberError(principalIn(period, annuity)) : failures.number
  },
})
