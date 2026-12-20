import { defineFunction } from '../../values/define-function.ts'
import { reciprocalHyperbolic } from '../../values/hyperbolic.ts'

export const csch = defineFunction({
  name: 'CSCH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => reciprocalHyperbolic(x, 'csch'),
})
