import { exponent, logarithm } from '@office/core'
import { defineFunction } from '../../values/define-function.ts'
import { valuesOnLine } from '../../values/regression.ts'

export const growth = defineFunction({
  name: 'GROWTH', takes: ['array', 'array??', 'array??', 'truth??'], gives: 'block', errors: 'passed',
  calculate: (_, ys, xs, wanted, free = true) => valuesOnLine(ys, xs, wanted, free ? 'anywhere' : 'zero', { read: (y) => (y > 0 ? logarithm(y) : Number.NaN), show: exponent }),
})
