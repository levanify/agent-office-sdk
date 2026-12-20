import { defineFunction } from '../../values/define-function.ts'
import { oneTailedTest } from '../../values/one-tailed.ts'

export const ztest = defineFunction({
  name: 'ZTEST', takes: ['values', 'number', 'number??'], errors: 'passed',
  calculate: oneTailedTest,
})
