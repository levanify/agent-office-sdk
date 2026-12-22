import { defineFunction } from '../../values/define-function.ts'
import { numericTotal } from '../../values/totals.ts'

export const average = defineFunction({
  name: 'AVERAGE',
  takes: ['values*'],
  least: 1,
  errors: 'passed',
  calculate: (desk, inputs) => numericTotal(desk, inputs, 'average'),
})
