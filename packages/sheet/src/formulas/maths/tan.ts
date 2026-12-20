import { defineFunction } from '../../values/define-function.ts'
import { circular } from '../../values/unit-circle.ts'

export const tan = defineFunction({
  name: 'TAN', takes: ['number'], errors: 'passed',
  calculate: (_, x) => circular(x, 'tan'),
})
