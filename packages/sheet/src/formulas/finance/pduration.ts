import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { logarithm } from '@office/core'
import { orNumberError } from '../../values/annuity.ts'

export const pduration = defineFunction({
  name: 'PDURATION', takes: ['strict', 'strict', 'strict'], errors: 'passed',
  calculate: (_, rate, present, future) => {
    if (rate <= 0 || present <= 0 || future <= 0) return failures.number
    const growth = rate < 1e-8 ? rate * (1 - rate / 2) : logarithm(1 + rate)
    return orNumberError((logarithm(future) - logarithm(present)) / growth)
  },
})
