import { betaQuantile } from '../../values/beta-probability.ts'
import { defineFunction } from '../../values/define-function.ts'

export const betaInv = defineFunction({
  name: 'BETA.INV', takes: ['number', 'number', 'number', 'number??', 'number??'], errors: 'passed',
  calculate: betaQuantile,
})
