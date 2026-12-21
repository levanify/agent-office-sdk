import { defineFunction } from '../../values/define-function.ts'
import { percentRankOf } from '../../values/ranking.ts'

export const percentrankInc = defineFunction({
  name: 'PERCENTRANK.INC', takes: ['values', 'number', 'number?'], errors: 'passed',
  calculate: percentRankOf,
})
