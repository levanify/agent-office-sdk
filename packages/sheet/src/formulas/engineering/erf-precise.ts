import { defineFunction } from '../../values/define-function.ts'
import { errorThrough } from '../../values/normal.ts'

export const erfPrecise = defineFunction({
  name: 'ERF.PRECISE', takes: ['number'], errors: 'passed',
  calculate: (_, x) => errorThrough(x),
})
