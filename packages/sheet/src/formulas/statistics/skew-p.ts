import { defineFunction } from '../../values/define-function.ts'
import { moment } from '../../values/moments.ts'
import { numbersIn } from '../../values/samples.ts'

export const skewP = defineFunction({
  name: 'SKEW.P', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => moment(numbersIn(desk, inputs), 'population skew'),
})
