import { defineFunction } from '../../values/define-function.ts'

export const delta = defineFunction({
  name: 'DELTA', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, number, threshold = 0) => number === threshold ? 1 : 0,
})
