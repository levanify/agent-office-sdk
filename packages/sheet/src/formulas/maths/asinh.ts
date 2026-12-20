import { defineFunction } from '../../values/define-function.ts'
import { inverseHyperbolic } from '../../values/hyperbolic.ts'

export const asinh = defineFunction({
  name: 'ASINH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => inverseHyperbolic(x, 'asinh'),
})
