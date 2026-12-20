import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imsinh = defineFunction({
  name: 'IMSINH', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'sinh'),
})
