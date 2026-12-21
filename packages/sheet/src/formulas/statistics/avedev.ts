import { defineFunction } from '../../values/define-function.ts'
import { deviationOfRange } from '../../values/samples.ts'

export const avedev = defineFunction({
  name: 'AVEDEV', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => deviationOfRange(desk, inputs, 'absolute'),
})
