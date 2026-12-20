import { defineFunction } from '../../values/define-function.ts'
import { deviation, numbersWithWords } from '../../values/samples.ts'

export const stdeva = defineFunction({
  name: 'STDEVA', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => deviation(numbersWithWords(desk, inputs), 'sample'),
})
