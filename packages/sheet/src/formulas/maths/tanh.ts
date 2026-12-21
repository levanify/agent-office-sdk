import { defineFunction } from '../../values/define-function.ts'
import { hyperbolicTangent } from '../../values/hyperbolic.ts'

export const tanh = defineFunction({
  name: 'TANH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => hyperbolicTangent(x),
})
