import { defineFunction } from '../../values/define-function.ts'
import { reciprocalHyperbolic } from '../../values/hyperbolic.ts'

export const sech = defineFunction({
  name: 'SECH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => reciprocalHyperbolic(x, 'sech'),
})
