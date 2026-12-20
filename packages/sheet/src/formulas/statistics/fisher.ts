import { defineFunction } from '../../values/define-function.ts'
import { inverseHyperbolicTangent } from '../../values/hyperbolic.ts'

export const fisher = defineFunction({
  name: 'FISHER', takes: ['number'], errors: 'passed',
  calculate: (_, x) => inverseHyperbolicTangent(x),
})
