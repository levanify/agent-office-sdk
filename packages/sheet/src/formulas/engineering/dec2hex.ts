import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const dec2hex = defineFunction({
  name: 'DEC2HEX', takes: ['number', 'number?'], errors: 'passed',
  calculate: (_desk, number, places) => convertSigned(number, 10, 16, places),
})
