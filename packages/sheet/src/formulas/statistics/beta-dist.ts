import { betaDistribution } from '../../values/beta-probability.ts'
import { defineFunction } from '../../values/define-function.ts'

export const betaDist = defineFunction({
  name: 'BETA.DIST', takes: ['number', 'number', 'number', 'truth', 'number??', 'number??'], errors: 'passed',
  calculate: betaDistribution,
})
