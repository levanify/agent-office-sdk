import { binomialInterval } from '../../values/binomial.ts'
import { defineFunction } from '../../values/define-function.ts'

export const binomDistRange = defineFunction({
  name: 'BINOM.DIST.RANGE', takes: ['number', 'number', 'number', 'number??'], errors: 'passed',
  calculate: binomialInterval,
})
