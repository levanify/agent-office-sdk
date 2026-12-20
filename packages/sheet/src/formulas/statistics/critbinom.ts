import { binomialThreshold } from '../../values/binomial.ts'
import { defineFunction } from '../../values/define-function.ts'

export const critbinom = defineFunction({
  name: 'CRITBINOM', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: binomialThreshold,
})
