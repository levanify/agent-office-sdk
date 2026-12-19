import { defineFunction } from '../../values/define-function.ts'
import { component } from '../../values/complex-number.ts'

export const imaginary = defineFunction({
  name: 'IMAGINARY', takes: ['value'], errors: 'passed',
  calculate: (_desk, value) => component(value, 'imaginary'),
})
