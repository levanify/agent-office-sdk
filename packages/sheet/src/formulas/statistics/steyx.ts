import { defineFunction } from '../../values/define-function.ts'
import { pairedStatistic } from '../../values/paired-statistics.ts'

export const steyx = defineFunction({
  name: 'STEYX', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, ys, xs) => pairedStatistic(desk, xs, ys, 'standard error'),
})
