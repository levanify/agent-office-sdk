import { exponent, logarithm } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { mean, numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const geomean = defineFunction({
  name: 'GEOMEAN', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { const found = numbersIn(desk, inputs); return 'error' in found ? found : found.length === 0 || found.some((n) => n <= 0) ? failures.number : exponent(mean(found.map(logarithm))) },
})
