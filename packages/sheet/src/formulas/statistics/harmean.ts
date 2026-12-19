import { defineFunction } from '../../values/define-function.ts'
import { mean, numbersIn } from '../../values/samples.ts'
import { failures } from '../../values/value.ts'

export const harmean = defineFunction({
  name: 'HARMEAN', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { const found = numbersIn(desk, inputs); return 'error' in found ? found : found.length === 0 ? failures.missing : found.some((n) => n <= 0) ? failures.number : 1 / mean(found.map((n) => 1 / n)) },
})
