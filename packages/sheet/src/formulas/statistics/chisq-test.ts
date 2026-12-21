import { defineFunction } from '../../values/define-function.ts'
import { observedCounts } from '../../values/observed-counts.ts'

export const chisqTest = defineFunction({
  name: 'CHISQ.TEST', takes: ['array', 'array'], errors: 'passed',
  calculate: observedCounts,
})
