import { defineFunction } from '../../values/define-function.ts'
import { component } from '../../values/complex-number.ts'

export const imreal = defineFunction({
  name: 'IMREAL', takes: ['value'], errors: 'passed',
  calculate: (_desk, value) => component(value, 'real'),
})
