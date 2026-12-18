import { defineFunction } from '../../values/define-function.ts'
import { eachNumber } from '../../values/totals.ts'

export const min = defineFunction({
  name: 'MIN', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { let least = Number.POSITIVE_INFINITY; return eachNumber(desk, inputs, (n) => { if (n < least) least = n }) ?? (least === Number.POSITIVE_INFINITY ? 0 : least) },
})
