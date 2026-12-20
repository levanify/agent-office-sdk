import { defineFunction } from '../../values/define-function.ts'
import { dispersion, numbersIn } from '../../values/samples.ts'

export const avedev = defineFunction({
  name: 'AVEDEV', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => dispersion(numbersIn(desk, inputs), 'absolute'),
})
