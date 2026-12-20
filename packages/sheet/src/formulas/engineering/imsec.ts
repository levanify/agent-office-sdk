import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imsec = defineFunction({
  name: 'IMSEC', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'sec'),
})
