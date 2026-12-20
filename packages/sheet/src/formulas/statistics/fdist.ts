import { defineFunction } from '../../values/define-function.ts'
import { fDistribution } from '../../values/variance-ratio.ts'

export const fdist = defineFunction({
  name: 'FDIST', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: fDistribution,
})
