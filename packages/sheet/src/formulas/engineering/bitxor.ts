import { defineFunction } from '../../values/define-function.ts'
import { combineWords } from '../../values/binary-words.ts'

export const bitxor = defineFunction({
  name: 'BITXOR', takes: ['number', 'number'], errors: 'passed',
  calculate: (_desk, left, right) => combineWords(left, right, (a, b) => a ^ b),
})
