import { defineFunction } from '../../values/define-function.ts'
import { circular } from '../../values/unit-circle.ts'

export const csc = defineFunction({
  name: 'CSC', takes: ['number'], errors: 'passed',
  calculate: (_, x) => circular(x, 'csc'),
})
