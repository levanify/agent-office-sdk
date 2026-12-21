import { binomialProbability } from '../../values/binomial.ts'
import { defineFunction } from '../../values/define-function.ts'

export const binomdist = defineFunction({
  name: 'BINOMDIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: binomialProbability,
})
