import { defineFunction } from '../../values/define-function.ts'
import { pairedStatistic } from '../../values/paired-statistics.ts'

export const covar = defineFunction({
  name: 'COVAR', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, xs, ys) => pairedStatistic(desk, xs, ys, 'covariance'),
})
