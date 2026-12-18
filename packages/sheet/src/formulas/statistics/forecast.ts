import { defineFunction } from '../../values/define-function.ts'
import { onTheLine } from '../../values/samples.ts'

export const forecast = defineFunction({ name: 'FORECAST', takes: ['number', 'array', 'array'], errors: 'passed', calculate: (_, x, ys, xs) => onTheLine(x, ys, xs) })
