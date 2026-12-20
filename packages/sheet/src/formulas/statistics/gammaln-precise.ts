import { defineFunction } from '../../values/define-function.ts'
import { logGamma } from '../../values/gamma.ts'

export const gammalnPrecise = defineFunction({
  name: 'GAMMALN.PRECISE', takes: ['number'], errors: 'passed',
  calculate: (_, x) => logGamma(x),
})
