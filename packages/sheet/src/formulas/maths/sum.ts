import { defineFunction } from '../../values/define-function.ts'
import { eachNumber } from '../../values/totals.ts'

export const sum = defineFunction({
  name: 'SUM', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { let total = 0; return eachNumber(desk, inputs, (n) => { total += n }) ?? total },
})
