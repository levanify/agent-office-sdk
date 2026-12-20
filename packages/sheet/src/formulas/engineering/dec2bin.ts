import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const dec2bin = defineFunction({
  name: 'DEC2BIN', takes: ['number', 'number?'], errors: 'passed',
  calculate: (_desk, number, places) => convertSigned(number, 10, 2, places),
})
