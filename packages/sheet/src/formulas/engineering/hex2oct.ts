import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const hex2oct = defineFunction({
  name: 'HEX2OCT', takes: ['text', 'number?'], errors: 'passed',
  calculate: (_desk, text, places) => convertSigned(text, 16, 8, places),
})
