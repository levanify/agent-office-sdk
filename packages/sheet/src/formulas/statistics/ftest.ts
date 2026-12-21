import { defineFunction } from '../../values/define-function.ts'
import { compareVariances } from '../../values/variance-ratio.ts'

export const ftest = defineFunction({
  name: 'FTEST', takes: ['values', 'values'], errors: 'passed',
  calculate: compareVariances,
})
