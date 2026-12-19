import { defineFunction } from '../../values/define-function.ts'
import { component } from '../../values/complex-number.ts'

export const imabs = defineFunction({
  name: 'IMABS', takes: ['value'], errors: 'passed',
  calculate: (_desk, value) => component(value, 'absolute'),
})
