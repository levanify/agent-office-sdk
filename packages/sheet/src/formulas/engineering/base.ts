import { defineFunction } from '../../values/define-function.ts'
import { baseDigits } from '../../values/radix.ts'

export const base = defineFunction({
  name: 'BASE', takes: ['number', 'number', 'number?'], errors: 'passed',
  calculate: (_desk, number, radix, width) => baseDigits(number, radix, width),
})
