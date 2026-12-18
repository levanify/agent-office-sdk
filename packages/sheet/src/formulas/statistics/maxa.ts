import { defineFunction } from '../../values/define-function.ts'
import { numbersWithWords } from '../../values/samples.ts'

export const maxa = defineFunction({
  name: 'MAXA', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { const found = numbersWithWords(desk, inputs); return 'error' in found ? found : found.length === 0 ? 0 : found.reduce((a, b) => (b > a ? b : a)) },
})
