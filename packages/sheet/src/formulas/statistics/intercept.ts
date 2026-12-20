import { defineFunction } from '../../values/define-function.ts'
import { pairedStatistic } from '../../values/paired-statistics.ts'

export const intercept = defineFunction({
  name: 'INTERCEPT', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, ys, xs) => pairedStatistic(desk, xs, ys, { at: 0 }),
})
