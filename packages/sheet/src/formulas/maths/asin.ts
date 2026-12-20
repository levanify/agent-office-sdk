import { angle } from '../../values/angle.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const asin = defineFunction({
  name: 'ASIN', takes: ['number'], errors: 'passed',
  calculate: (_, x) => Math.abs(x) > 1 ? failures.number : angle(Math.sqrt((1 - x) * (1 + x)), x),
})
