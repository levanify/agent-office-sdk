import { defineFunction } from '../../values/define-function.ts'
import { orNumberError, paymentOf } from '../../values/annuity.ts'

export const pmt = defineFunction({
  name: 'PMT', takes: ['number', 'number', 'number', 'number?', 'number?'], errors: 'passed',
  calculate: (_, rate, periods, present, future = 0, atStart = 0) => orNumberError(paymentOf({ rate, periods, present, future, atStart })),
})
