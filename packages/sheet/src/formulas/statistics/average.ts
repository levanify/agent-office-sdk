import { defineFunction } from '../../values/define-function.ts'
import { eachNumber } from '../../values/totals.ts'
import { failures } from '../../values/value.ts'

export const average = defineFunction({
  name: 'AVERAGE', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { let total = 0, count = 0; return eachNumber(desk, inputs, (n) => { total += n; count++ }) ?? (count === 0 ? failures.zero : total / count) },
})
