import { defineFunction } from '../../values/define-function.ts'
import { combine } from '../../values/complex-number.ts'

export const imsub = defineFunction({
  name: 'IMSUB', takes: ['value', 'value'], errors: 'passed',
  calculate: (desk, left, right) => combine(desk, [left, right], 'subtract'),
})
