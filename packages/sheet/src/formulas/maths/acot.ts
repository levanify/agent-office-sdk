import { angle } from '../../values/angle.ts'
import { defineFunction } from '../../values/define-function.ts'

export const acot = defineFunction({
  name: 'ACOT', takes: ['number'], errors: 'passed',
  calculate: (_, x) => angle(x, 1),
})
