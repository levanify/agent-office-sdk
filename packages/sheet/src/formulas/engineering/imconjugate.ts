import { defineFunction } from '../../values/define-function.ts'
import { component } from '../../values/complex-number.ts'

export const imconjugate = defineFunction({
  name: 'IMCONJUGATE', takes: ['value'], errors: 'passed',
  calculate: (_desk, value) => component(value, 'conjugate'),
})
