import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const sqrtpi = defineFunction({
  name: 'SQRTPI', takes: ['number'], errors: 'passed',
  calculate: (_, x) => x < 0 ? failures.number : Math.sqrt(x) * Math.sqrt(Math.PI),
})
