import { angle } from '../../values/angle.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const acos = defineFunction({
  name: 'ACOS', takes: ['number'], errors: 'passed',
  calculate: (_, x) => Math.abs(x) > 1 ? failures.number : angle(x, Math.sqrt((1 - x) * (1 + x))),
})
