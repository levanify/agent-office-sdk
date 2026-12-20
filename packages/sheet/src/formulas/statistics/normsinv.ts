import { defineFunction } from '../../values/define-function.ts'
import { normalQuantile } from '../../values/normal.ts'

export const normsinv = defineFunction({
  name: 'NORMSINV', takes: ['number'], errors: 'passed',
  calculate: (_, below) => normalQuantile(below, 0, 1),
})
