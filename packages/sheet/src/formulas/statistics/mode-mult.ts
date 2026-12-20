import { defineFunction } from '../../values/define-function.ts'
import { mostFrequent } from '../../values/modes.ts'

export const modeMult = defineFunction({
  name: 'MODE.MULT', takes: ['values*'], least: 1, gives: 'block', errors: 'passed',
  calculate: (desk, inputs) => mostFrequent(desk, inputs, 'multiple'),
})
