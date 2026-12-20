import { defineFunction } from '../../values/define-function.ts'
import { normalDensity } from '../../values/normal.ts'

export const phi = defineFunction({
  name: 'PHI', takes: ['number'], errors: 'passed',
  calculate: (_, x) => normalDensity(x),
})
