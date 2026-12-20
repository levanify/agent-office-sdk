import { defineFunction } from '../../values/define-function.ts'
import { percentRankOf } from '../../values/ranking.ts'

export const percentrank = defineFunction({
  name: 'PERCENTRANK', takes: ['values', 'number', 'number?'], errors: 'passed',
  calculate: (desk, among, number, digits) => percentRankOf(desk, among, number, digits, 'legacy'),
})
