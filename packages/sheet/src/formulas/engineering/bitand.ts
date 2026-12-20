import { defineFunction } from '../../values/define-function.ts'
import { combineWords } from '../../values/binary-words.ts'

export const bitand = defineFunction({
  name: 'BITAND', takes: ['number', 'number'], errors: 'passed',
  calculate: (_desk, left, right) => combineWords(left, right, (a, b) => a & b),
})
