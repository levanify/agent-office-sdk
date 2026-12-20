import { angle } from '../../values/angle.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const atan2 = defineFunction({
  name: 'ATAN2', takes: ['number', 'number'], errors: 'passed',
  calculate: (_, x, y) => x === 0 && y === 0 ? failures.zero : angle(x, y),
})
