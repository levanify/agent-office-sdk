import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imsin = defineFunction({
  name: 'IMSIN', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'sin'),
})
