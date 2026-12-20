import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const bin2dec = defineFunction({
  name: 'BIN2DEC', takes: ['text'], errors: 'passed',
  calculate: (_desk, text) => convertSigned(text, 2, 10),
})
