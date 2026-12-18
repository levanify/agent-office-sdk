import { defineFunction } from '../../values/define-function.ts'
import { mean, numbersWithWords } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const averagea = defineFunction({
  name: 'AVERAGEA', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { const found = numbersWithWords(desk, inputs); return 'error' in found ? found : found.length === 0 ? failures.zero : mean(found) },
})
