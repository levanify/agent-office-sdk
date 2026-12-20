import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imln = defineFunction({
  name: 'IMLN', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'ln'),
})
