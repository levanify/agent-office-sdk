import { defineFunction } from '../../values/define-function.ts'
import { fDistribution } from '../../values/variance-ratio.ts'

export const fDist = defineFunction({
  name: 'F.DIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: fDistribution,
})
