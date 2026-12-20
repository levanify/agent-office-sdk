import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imsqrt = defineFunction({
  name: 'IMSQRT', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'sqrt'),
})
