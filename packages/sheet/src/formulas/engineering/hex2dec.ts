import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const hex2dec = defineFunction({
  name: 'HEX2DEC', takes: ['text'], errors: 'passed',
  calculate: (_desk, text) => convertSigned(text, 16, 10),
})
