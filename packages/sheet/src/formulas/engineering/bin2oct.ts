import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const bin2oct = defineFunction({
  name: 'BIN2OCT', takes: ['text', 'number?'], errors: 'passed',
  calculate: (_desk, text, places) => convertSigned(text, 2, 8, places),
})
