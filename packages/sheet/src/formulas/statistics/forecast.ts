import { defineFunction } from '../../values/define-function.ts'
import { pairedStatistic } from '../../values/paired-statistics.ts'

export const forecast = defineFunction({
  name: 'FORECAST', takes: ['number', 'array', 'array'], errors: 'passed',
  calculate: (desk, value, ys, xs) => pairedStatistic(desk, xs, ys, { at: value }),
})
