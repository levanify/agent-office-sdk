import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imexp = defineFunction({
  name: 'IMEXP', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'exp'),
})
