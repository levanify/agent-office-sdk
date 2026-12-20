import { defineFunction } from '../../values/define-function.ts'
import { decimalDigits } from '../../values/radix.ts'

export const decimal = defineFunction({
  name: 'DECIMAL', takes: ['text', 'number'], errors: 'passed',
  calculate: (_desk, text, radix) => decimalDigits(text, radix),
})
