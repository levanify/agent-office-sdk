import { defineFunction } from '../../values/define-function.ts'
import { component } from '../../values/complex-number.ts'

export const imargument = defineFunction({
  name: 'IMARGUMENT', takes: ['value'], errors: 'passed',
  calculate: (_desk, value) => component(value, 'angle'),
})
