import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imtanh = defineFunction({
  name: 'IMTANH', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'tanh'),
})
