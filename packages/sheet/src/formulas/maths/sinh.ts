import { defineFunction } from '../../values/define-function.ts'
import { scaledHyperbolic } from '../../values/hyperbolic.ts'

export const sinh = defineFunction({
  name: 'SINH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => {
    const { sh, decay } = scaledHyperbolic(x)
    return sh / decay
  },
})
