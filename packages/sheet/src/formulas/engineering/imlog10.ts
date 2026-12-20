import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imlog10 = defineFunction({
  name: 'IMLOG10', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'log10'),
})
