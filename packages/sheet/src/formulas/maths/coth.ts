import { defineFunction } from '../../values/define-function.ts'
import { reciprocalHyperbolic } from '../../values/hyperbolic.ts'

export const coth = defineFunction({
  name: 'COTH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => reciprocalHyperbolic(x, 'coth'),
})
