import { defineFunction } from '../../values/define-function.ts'
import { awayToParity } from '../../values/whole-steps.ts'

export const even = defineFunction({
  name: 'EVEN', takes: ['number'], errors: 'passed',
  calculate: (_, x) => awayToParity(x, 0),
})
