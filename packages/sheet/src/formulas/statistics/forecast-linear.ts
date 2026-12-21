import { defineFunction } from '../../values/define-function.ts'
import { pairedStatistic } from '../../values/paired-statistics.ts'

export const forecastLinear = defineFunction({
  name: 'FORECAST.LINEAR', takes: ['number', 'array', 'array'], errors: 'passed',
  calculate: (desk, value, ys, xs) => pairedStatistic(desk, xs, ys, { at: value }),
})
