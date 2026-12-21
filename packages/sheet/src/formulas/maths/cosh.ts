import { defineFunction } from '../../values/define-function.ts'
import { scaledHyperbolic } from '../../values/hyperbolic.ts'

export const cosh = defineFunction({
  name: 'COSH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => {
    const { ch, decay } = scaledHyperbolic(x)
    return ch / decay
  },
})
