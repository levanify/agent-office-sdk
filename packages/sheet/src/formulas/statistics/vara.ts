import { defineFunction } from '../../values/define-function.ts'
import { variance, numbersWithWords } from '../../values/samples.ts'

export const vara = defineFunction({
  name: 'VARA', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => variance(numbersWithWords(desk, inputs), 'sample'),
})
