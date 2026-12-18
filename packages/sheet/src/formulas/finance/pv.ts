import { defineFunction } from '../../values/define-function.ts'
import { orNumberError, presentOf } from '../../values/annuity.ts'

export const pv = defineFunction({
  name: 'PV', takes: ['number', 'number', 'number', 'number?', 'number?'], errors: 'passed',
  calculate: (_, rate, periods, payment, future = 0, atStart = 0) => orNumberError(presentOf(rate, periods, payment, future, atStart)),
})
