import { defineFunction } from '../../values/define-function.ts'
import { compareVariances } from '../../values/variance-ratio.ts'

export const fTest = defineFunction({
  name: 'F.TEST', takes: ['values', 'values'], errors: 'passed',
  calculate: compareVariances,
})
