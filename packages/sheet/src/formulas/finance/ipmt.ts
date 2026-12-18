import { defineFunction } from '../../values/define-function.ts'
import { interestIn, isPeriodOf, orNumberError } from '../../values/annuity.ts'
import { failures } from '../../values/value.ts'

export const ipmt = defineFunction({
  name: 'IPMT', takes: ['number', 'number', 'number', 'number', 'number?', 'number?'], errors: 'passed',
  calculate: (_, rate, period, periods, present, future = 0, atStart = 0) => {
    const annuity = { rate, periods, present, future, atStart }
    return isPeriodOf(period, annuity) ? orNumberError(interestIn(period, annuity)) : failures.number
  },
})
