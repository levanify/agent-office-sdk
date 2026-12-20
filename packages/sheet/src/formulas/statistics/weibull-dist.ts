import { defineFunction } from '../../values/define-function.ts'
import { weibullAt } from '../../values/lifetime.ts'

export const weibullDist = defineFunction({
  name: 'WEIBULL.DIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: (_, x, shape, scale, cumulative) => weibullAt(x, shape, scale, cumulative),
})
