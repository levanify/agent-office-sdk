import { defineFunction } from '../../values/define-function.ts'
import { fDistribution } from '../../values/variance-ratio.ts'

export const fDistRt = defineFunction({
  name: 'F.DIST.RT', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: fDistribution,
})
