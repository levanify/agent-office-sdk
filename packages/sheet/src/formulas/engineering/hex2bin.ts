import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const hex2bin = defineFunction({
  name: 'HEX2BIN', takes: ['text', 'number?'], errors: 'passed',
  calculate: (_desk, text, places) => convertSigned(text, 16, 2, places),
})
