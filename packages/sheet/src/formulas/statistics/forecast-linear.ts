import { defineFunction } from '../../values/define-function.ts'
import { onTheLine } from '../../values/samples.ts'

export const forecastLinear = defineFunction({ name: 'FORECAST.LINEAR', takes: ['number', 'array', 'array'], errors: 'passed', calculate: (desk, x, ys, xs) => onTheLine(desk, x, ys, xs) })
