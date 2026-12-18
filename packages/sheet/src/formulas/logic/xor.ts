import { defineFunction } from '../../values/define-function.ts'
import { truthsIn } from '../../values/truths.ts'

export const xor = defineFunction({
  name: 'XOR', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => { const found = truthsIn(desk, inputs); return 'error' in found ? found : found.yes % 2 === 1 },
})
