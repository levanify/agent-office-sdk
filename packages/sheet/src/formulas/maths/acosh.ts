import { defineFunction } from '../../values/define-function.ts'
import { inverseHyperbolic } from '../../values/hyperbolic.ts'

export const acosh = defineFunction({
  name: 'ACOSH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => inverseHyperbolic(x, 'acosh'),
})
