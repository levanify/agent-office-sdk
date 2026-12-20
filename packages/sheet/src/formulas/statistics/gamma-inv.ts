import { defineFunction } from '../../values/define-function.ts'
import { gammaQuantile } from '../../values/gamma-probability.ts'

export const gammaInv = defineFunction({
  name: 'GAMMA.INV', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: gammaQuantile,
})
