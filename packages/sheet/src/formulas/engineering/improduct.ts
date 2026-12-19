import { defineFunction } from '../../values/define-function.ts'
import { combine } from '../../values/complex-number.ts'

export const improduct = defineFunction({
  name: 'IMPRODUCT', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => combine(desk, inputs, 'product'),
})
