import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { failures } from '../../values/value.ts'
import { logarithm } from '@office/core'

export const nper = defineFunction({
  name: 'NPER', takes: ['number', 'number', 'number', 'number?', 'number?'], errors: 'passed',
  calculate: (_, rate, payment, present, future = 0, atStart = 0) => {
    if (rate === 0) return payment === 0 ? failures.zero : -(present + future) / payment
    if (rate <= -1) return failures.number
    const paid = payment * (atStart === 0 ? 1 : 1 + rate), share = (paid - future * rate) / (present * rate + paid)
    return share > 0 ? orNumberError(logarithm(share) / logarithm(1 + rate)) : failures.number
  },
})
