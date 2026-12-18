import { defineFunction } from '../../values/define-function.ts'
import { eachNumber } from '../../values/totals.ts'

export const max = defineFunction({
  name: 'MAX', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { let most = Number.NEGATIVE_INFINITY; return eachNumber(desk, inputs, (n) => { if (n > most) most = n }) ?? (most === Number.NEGATIVE_INFINITY ? 0 : most) },
})
