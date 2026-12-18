import { defineFunction } from '../../values/define-function.ts'
import { percentileOf } from '../../values/ranking.ts'

export const percentileInc = defineFunction({ name: 'PERCENTILE.INC', takes: ['values', 'number'], errors: 'passed', calculate: percentileOf })
