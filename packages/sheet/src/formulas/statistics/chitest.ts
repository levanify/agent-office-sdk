import { defineFunction } from '../../values/define-function.ts'
import { observedCounts } from '../../values/observed-counts.ts'

export const chitest = defineFunction({
  name: 'CHITEST', takes: ['array', 'array'], errors: 'passed',
  calculate: observedCounts,
})
