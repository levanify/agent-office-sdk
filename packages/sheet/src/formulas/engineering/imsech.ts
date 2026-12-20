import { defineFunction } from '../../values/define-function.ts'
import { transformed } from '../../values/complex-number.ts'

export const imsech = defineFunction({
  name: 'IMSECH', takes: ['value'], errors: 'passed',
  calculate: (desk, value) => transformed(desk, value, 'sech'),
})
