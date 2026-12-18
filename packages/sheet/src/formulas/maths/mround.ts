import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const mround = defineFunction({
  name: 'MROUND', takes: ['number', 'number'], errors: 'passed',
  calculate: (_, x, multiple) => (multiple === 0 || x === 0 ? 0 : x * multiple < 0 ? failures.number : Math.round(x / multiple) * multiple),
})
