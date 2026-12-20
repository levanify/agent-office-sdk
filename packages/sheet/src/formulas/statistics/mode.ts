import { defineFunction } from '../../values/define-function.ts'
import { mostFrequent } from '../../values/modes.ts'

export const mode = defineFunction({
  name: 'MODE', takes: ['values*'], least: 1, errors: 'passed',
  calculate: (desk, inputs) => mostFrequent(desk, inputs, 'legacy'),
})
