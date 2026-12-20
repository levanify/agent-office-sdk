import { defineFunction } from '../../values/define-function.ts'
import { gammaDistribution } from '../../values/gamma-probability.ts'

export const gammadist = defineFunction({
  name: 'GAMMADIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: gammaDistribution,
})
