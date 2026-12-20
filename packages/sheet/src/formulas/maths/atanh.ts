import { defineFunction } from '../../values/define-function.ts'
import { logOnePlus } from '../../values/hyperbolic.ts'
import { failures } from '../../values/value.ts'

export const atanh = defineFunction({
  name: 'ATANH', takes: ['number'], errors: 'passed',
  calculate: (_, x) => {
    const size = Math.abs(x)
    return size >= 1 ? failures.number : Math.sign(x) * logOnePlus(2 * size / (1 - size)) / 2
  },
})
