import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const bin2hex = defineFunction({
  name: 'BIN2HEX', takes: ['text', 'number?'], errors: 'passed',
  calculate: (_desk, text, places) => convertSigned(text, 2, 16, places),
})
