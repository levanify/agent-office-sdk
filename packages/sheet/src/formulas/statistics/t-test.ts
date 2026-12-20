import { compareMeans } from '../../values/compare-means.ts'
import { defineFunction } from '../../values/define-function.ts'

export const tTest = defineFunction({
  name: 'T.TEST', takes: ['array', 'array', 'number', 'number'], errors: 'passed',
  calculate: compareMeans,
})
