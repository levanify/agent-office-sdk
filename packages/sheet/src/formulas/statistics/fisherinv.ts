import { defineFunction } from '../../values/define-function.ts'
import { hyperbolicTangent } from '../../values/hyperbolic.ts'

export const fisherinv = defineFunction({
  name: 'FISHERINV', takes: ['number'], errors: 'passed',
  calculate: (_, x) => hyperbolicTangent(x),
})
