import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const oct2dec = defineFunction({
  name: 'OCT2DEC', takes: ['text'], errors: 'passed',
  calculate: (_desk, text) => convertSigned(text, 8, 10),
})
