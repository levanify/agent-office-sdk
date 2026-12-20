import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imcoth = defineFunction({
  name: 'IMCOTH', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'coth'),
})
