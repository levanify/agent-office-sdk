import { defineFunction } from '../../values/define-function.ts'
import { written } from '../../values/complex-number.ts'

export const complex = defineFunction({
  name: 'COMPLEX', takes: ['number', 'number', 'text?'], errors: 'passed',
  calculate: (_desk, real, imaginary, suffix) => written(real, imaginary, suffix),
})
