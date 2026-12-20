import { defineFunction } from '../../values/define-function.ts'
import { deviation, numbersWithWords } from '../../values/samples.ts'

export const stdevpa = defineFunction({
  name: 'STDEVPA', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => deviation(numbersWithWords(desk, inputs), 'population'),
})
