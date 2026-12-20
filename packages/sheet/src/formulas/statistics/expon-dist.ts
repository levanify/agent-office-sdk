import { defineFunction } from '../../values/define-function.ts'
import { exponentialAt } from '../../values/lifetime.ts'

export const exponDist = defineFunction({
  name: 'EXPON.DIST', takes: ['number', 'number', 'truth'], errors: 'passed',
  calculate: (_, x, rate, cumulative) => exponentialAt(x, rate, cumulative),
})
