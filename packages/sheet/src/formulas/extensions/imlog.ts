import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imlog = defineFunction({
  name: 'IMLOG', takes: ['value', 'number'], errors: 'passed',
  calculate: (desk, value, base) => transformed(desk, value, 'log', base),
})
