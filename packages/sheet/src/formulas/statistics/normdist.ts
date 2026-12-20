import { defineFunction } from '../../values/define-function.ts'
import { normalAt } from '../../values/normal.ts'

export const normdist = defineFunction({
  name: 'NORMDIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: (_, x, mean, deviation, cumulative) => normalAt(x, mean, deviation, cumulative),
})
