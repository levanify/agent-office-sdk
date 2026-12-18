import { defineFunction } from '../../values/define-function.ts'
import { valuesOnLine } from '../../values/regression.ts'

export const trend = defineFunction({
  name: 'TREND', takes: ['array', 'array??', 'array??', 'truth??'], gives: 'block', errors: 'passed',
  calculate: (_, ys, xs, wanted, free = true) => valuesOnLine(ys, xs, wanted, free ? 'anywhere' : 'zero', { read: (y) => y, show: (y) => y }),
})
