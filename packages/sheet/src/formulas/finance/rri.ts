import { defineFunction } from '../../values/define-function.ts'
import { orNumberError } from '../../values/annuity.ts'
import { failures } from '../../values/value.ts'
import { power } from '@office/core'

export const rri = defineFunction({
  name: 'RRI', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, periods, present, future) => (periods <= 0 ? failures.number : orNumberError(power(future / present, 1 / periods) - 1)),
})
