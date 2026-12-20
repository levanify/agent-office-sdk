import { defineFunction } from '../../values/define-function.ts'
import { pairedSum } from '../../values/samples.ts'

export const sumxmy2 = defineFunction({
  name: 'SUMXMY2', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, xs, ys) => pairedSum(desk, xs, ys, (x, y) => (x - y) * (x - y)),
})
