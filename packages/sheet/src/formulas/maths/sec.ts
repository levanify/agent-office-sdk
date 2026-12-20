import { defineFunction } from '../../values/define-function.ts'
import { circular } from '../../values/unit-circle.ts'

export const sec = defineFunction({
  name: 'SEC', takes: ['number'], errors: 'passed',
  calculate: (_, x) => circular(x, 'sec'),
})
