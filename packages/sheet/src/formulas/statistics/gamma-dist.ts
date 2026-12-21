import { defineFunction } from '../../values/define-function.ts'
import { gammaDistribution } from '../../values/gamma-probability.ts'

export const gammaDist = defineFunction({
  name: 'GAMMA.DIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: gammaDistribution,
})
