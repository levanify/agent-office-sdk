import { defineFunction } from '../../values/define-function.ts'
import { deviationOfRange } from '../../values/samples.ts'

export const devsq = defineFunction({
  name: 'DEVSQ', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => deviationOfRange(desk, inputs, 'squares'),
})
