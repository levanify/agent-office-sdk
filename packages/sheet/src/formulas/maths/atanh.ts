import { defineFunction } from '../../values/define-function.ts'
import { inverseHyperbolicTangent } from '../../values/hyperbolic.ts'

export const atanh = defineFunction({
  name: 'ATANH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => inverseHyperbolicTangent(x),
})
