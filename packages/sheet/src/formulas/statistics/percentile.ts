import { defineFunction } from '../../values/define-function.ts'
import { percentileOf } from '../../values/ranking.ts'

export const percentile = defineFunction({ name: 'PERCENTILE', takes: ['values', 'number'], errors: 'passed', calculate: percentileOf })
