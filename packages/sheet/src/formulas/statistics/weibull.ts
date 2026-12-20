import { defineFunction } from '../../values/define-function.ts'
import { weibullAt } from '../../values/lifetime.ts'

export const weibull = defineFunction({
  name: 'WEIBULL', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: (_, x, shape, scale, cumulative) => weibullAt(x, shape, scale, cumulative),
})
