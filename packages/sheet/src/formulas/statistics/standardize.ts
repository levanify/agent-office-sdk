import { defineFunction } from '../../values/define-function.ts'
import { standardized } from '../../values/normal.ts'

export const standardize = defineFunction({
  name: 'STANDARDIZE', takes: ['number', 'number', 'number'], errors: 'passed',
  calculate: (_, x, mean, deviation) => standardized(x, mean, deviation),
})
