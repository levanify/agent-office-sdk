import { defineFunction } from '../../values/define-function.ts'
import { lognormalAt } from '../../values/normal.ts'

export const lognormDist = defineFunction({
  name: 'LOGNORM.DIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: (_, x, mean, deviation, cumulative) => lognormalAt(x, mean, deviation, cumulative),
})
