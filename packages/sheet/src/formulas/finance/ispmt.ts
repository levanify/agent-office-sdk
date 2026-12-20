import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'
import { orNumberError } from '../../values/annuity.ts'

export const ispmt = defineFunction({
  name: 'ISPMT', takes: ['strict', 'strict', 'strict', 'strict'], errors: 'passed',
  calculate: (_, rate, period, periods, present) => periods === 0 ? failures.zero : orNumberError(rate * present * (period / periods - 1)),
})
