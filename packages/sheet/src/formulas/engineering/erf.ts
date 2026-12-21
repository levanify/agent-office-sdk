import { defineFunction } from '../../values/define-function.ts'
import { errorBetween, errorThrough } from '../../values/normal.ts'

export const erf = defineFunction({
  name: 'ERF', takes: ['number', 'number??'], errors: 'passed',
  calculate: (_, start, end) => end === undefined ? errorThrough(start) : errorBetween(start, end),
})
