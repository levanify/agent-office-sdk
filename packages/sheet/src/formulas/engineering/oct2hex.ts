import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const oct2hex = defineFunction({
  name: 'OCT2HEX', takes: ['text', 'number?'], errors: 'passed',
  calculate: (_desk, text, places) => convertSigned(text, 8, 16, places),
})
