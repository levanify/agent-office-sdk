import { negativeBinomial } from '../../values/binomial.ts'
import { defineFunction } from '../../values/define-function.ts'

export const negbinomdist = defineFunction({
  name: 'NEGBINOMDIST', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: negativeBinomial,
})
