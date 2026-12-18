import { logarithm, logarithm10, power } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const log = defineFunction({
  name: 'LOG', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, x, base = 10) => {
    if (x <= 0 || base <= 0) return failures.number
    if (base === 1) return failures.zero
    if (base === 10) return logarithm10(x)
    const found = logarithm(x) / logarithm(base), whole = Math.round(found)
    return power(base, whole) === x ? whole : found
  },
})
