import { defineFunction } from '../../values/define-function.ts'
import { pairedStatistic } from '../../values/paired-statistics.ts'

export const covarianceS = defineFunction({
  name: 'COVARIANCE.S', takes: ['array', 'array'], errors: 'passed',
  calculate: (desk, xs, ys) => pairedStatistic(desk, xs, ys, 'sample covariance'),
})
