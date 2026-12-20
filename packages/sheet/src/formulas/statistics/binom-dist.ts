import { binomialProbability } from '../../values/binomial.ts'
import { defineFunction } from '../../values/define-function.ts'

export const binomDist = defineFunction({
  name: 'BINOM.DIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: binomialProbability,
})
