import { defineFunction } from '../../values/define-function.ts'
import { normalBelow, normalDensity } from '../../values/normal.ts'
import { failures } from '../../values/value.ts'

export const normDist = defineFunction({
  name: 'NORM.DIST', takes: ['number', 'number', 'number', 'truth'], errors: 'passed',
  calculate: (_, x, mean, deviation, whole) => {
    const z = (x - mean) / deviation
    return deviation <= 0 ? failures.number : whole ? normalBelow(z) : normalDensity(z) / deviation
  },
})
