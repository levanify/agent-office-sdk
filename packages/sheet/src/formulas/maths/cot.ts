import { defineFunction } from '../../values/define-function.ts'
import { circular } from '../../values/unit-circle.ts'

export const cot = defineFunction({
  name: 'COT', takes: ['number'], errors: 'passed',
  calculate: (_, x) => circular(x, 'cot'),
})
