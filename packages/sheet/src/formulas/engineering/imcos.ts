import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imcos = defineFunction({
  name: 'IMCOS', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'cos'),
})
