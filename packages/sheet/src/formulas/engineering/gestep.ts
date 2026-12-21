import { defineFunction } from '../../values/define-function.ts'

export const gestep = defineFunction({
  name: 'GESTEP', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, number, threshold = 0) => number >= threshold ? 1 : 0,
})
