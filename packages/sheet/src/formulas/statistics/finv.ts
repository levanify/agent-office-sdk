import { defineFunction } from '../../values/define-function.ts'
import { fQuantile } from '../../values/variance-ratio.ts'

export const finv = defineFunction({
  name: 'FINV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: fQuantile,
})
