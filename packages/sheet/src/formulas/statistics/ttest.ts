import { compareMeans } from '../../values/compare-means.ts'
import { defineFunction } from '../../values/define-function.ts'

export const ttest = defineFunction({
  name: 'TTEST', takes: ['array', 'array', 'number', 'number'], errors: 'passed',
  calculate: compareMeans,
})
