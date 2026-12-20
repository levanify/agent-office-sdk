import { defineFunction } from '../../values/define-function.ts'
import { poissonAt } from '../../values/gamma-probability.ts'

export const poissonDist = defineFunction({
  name: 'POISSON.DIST', takes: ['number', 'number', 'truth'], errors: 'passed',
  calculate: poissonAt,
})
