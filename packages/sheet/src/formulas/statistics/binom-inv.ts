import { binomialThreshold } from '../../values/binomial.ts'
import { defineFunction } from '../../values/define-function.ts'

export const binomInv = defineFunction({
  name: 'BINOM.INV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: binomialThreshold,
})
