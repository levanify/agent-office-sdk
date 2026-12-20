import { defineFunction } from '../../values/define-function.ts'
import { awayToParity } from '../../values/whole-steps.ts'

export const odd = defineFunction({
  name: 'ODD', takes: ['number'], errors: 'passed',
  calculate: (_, x) => awayToParity(x, 1),
})
