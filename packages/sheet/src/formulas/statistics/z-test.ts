import { defineFunction } from '../../values/define-function.ts'
import { oneTailedTest } from '../../values/one-tailed.ts'

export const zTest = defineFunction({
  name: 'Z.TEST', takes: ['values', 'number', 'number??'], errors: 'passed',
  calculate: oneTailedTest,
})
