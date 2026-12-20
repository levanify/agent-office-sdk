import { defineFunction } from '../../values/define-function.ts'
import { circular } from '../../values/unit-circle.ts'

export const cos = defineFunction({
  name: 'COS', takes: ['number'], errors: 'passed',
  calculate: (desk, x) => circular(x, 'cos', desk.calculationGeneration === 12),
})
