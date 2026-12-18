import { defineFunction } from '../../values/define-function.ts'
import { futureOf, orNumberError } from '../../values/annuity.ts'

export const fv = defineFunction({
  name: 'FV', takes: ['number', 'number', 'number', 'number?', 'number?'], errors: 'passed',
  calculate: (_, rate, periods, payment, present = 0, atStart = 0) => orNumberError(futureOf(rate, periods, payment, present, atStart)),
})
