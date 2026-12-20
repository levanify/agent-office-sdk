import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const impower = defineFunction({
  name: 'IMPOWER', takes: ['value', 'number'], errors: 'passed',
  calculate: (desk, value, by) => transformed(desk, value, 'power', by),
})
