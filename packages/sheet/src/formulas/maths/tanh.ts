import { defineFunction } from '../../values/define-function.ts'
import { scaledHyperbolic } from '../../values/hyperbolic.ts'

export const tanh = defineFunction({
  name: 'TANH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => {
    const { sh, ch } = scaledHyperbolic(x)
    return sh / ch
  },
})
