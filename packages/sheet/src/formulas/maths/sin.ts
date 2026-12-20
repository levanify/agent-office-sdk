import { defineFunction } from '../../values/define-function.ts'
import { circular } from '../../values/unit-circle.ts'

export const sin = defineFunction({
  name: 'SIN', takes: ['number'], errors: 'passed',
  calculate: (_, x) => circular(x, 'sin'),
})
