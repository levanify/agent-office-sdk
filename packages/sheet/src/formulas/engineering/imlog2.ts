import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imlog2 = defineFunction({
  name: 'IMLOG2', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'log2'),
})
