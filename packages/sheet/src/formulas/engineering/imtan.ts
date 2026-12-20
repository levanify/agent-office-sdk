import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imtan = defineFunction({
  name: 'IMTAN', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'tan'),
})
