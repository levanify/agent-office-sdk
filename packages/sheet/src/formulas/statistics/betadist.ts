import { betaDistribution } from '../../values/beta-probability.ts'
import { defineFunction } from '../../values/define-function.ts'

export const betadist = defineFunction({
  name: 'BETADIST', takes: ['number', 'number', 'number', 'number??', 'number??'], errors: 'passed',
  calculate: (desk, x, a, b, start, end) => betaDistribution(desk, x, a, b, true, start, end),
})
