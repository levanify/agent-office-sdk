import { defineFunction } from '../../values/define-function.ts'
import { convertSigned } from '../../values/radix.ts'

export const dec2oct = defineFunction({
  name: 'DEC2OCT', takes: ['number', 'number?'], errors: 'passed',
  calculate: (_desk, number, places) => convertSigned(number, 10, 8, places),
})
