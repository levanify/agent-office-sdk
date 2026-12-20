import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imcot = defineFunction({
  name: 'IMCOT', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'cot'),
})
