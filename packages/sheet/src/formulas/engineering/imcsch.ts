import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imcsch = defineFunction({
  name: 'IMCSCH', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'csch'),
})
