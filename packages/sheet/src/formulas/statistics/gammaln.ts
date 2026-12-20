import { defineFunction } from '../../values/define-function.ts'
import { logGamma } from '../../values/gamma.ts'

export const gammaln = defineFunction({
  name: 'GAMMALN', takes: ['number'], errors: 'passed',
  calculate: (_, x) => logGamma(x),
})
