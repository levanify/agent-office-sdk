import { defineFunction } from '../../values/define-function.ts'
import { eachNumber } from '../../values/totals.ts'

export const product = defineFunction({
  name: 'PRODUCT', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { let total = 1, count = 0; return eachNumber(desk, inputs, (n) => { total *= n; count++ }) ?? (count === 0 ? 0 : total) },
})
