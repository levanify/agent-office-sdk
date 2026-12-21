import { negativeBinomial } from '../../values/binomial.ts'
import { defineFunction } from '../../values/define-function.ts'

export const negbinomDist = defineFunction({
  name: 'NEGBINOM.DIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: negativeBinomial,
})
