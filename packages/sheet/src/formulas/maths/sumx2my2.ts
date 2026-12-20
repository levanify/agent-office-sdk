import { defineFunction } from '../../values/define-function.ts'
import { pairedSum } from '../../values/samples.ts'

export const sumx2my2 = defineFunction({
  name: 'SUMX2MY2', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, xs, ys) => pairedSum(desk, xs, ys, (x, y) => x * x - y * y),
})
